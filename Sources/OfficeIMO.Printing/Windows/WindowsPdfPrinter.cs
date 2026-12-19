using System.ComponentModel;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Printing;

#if NET8_0_OR_GREATER
[SupportedOSPlatform("windows")]
#endif
internal static partial class WindowsPdfPrinter {
    internal static Task<IReadOnlyList<PrinterInfo>> GetPrintersAsync(CancellationToken token) => Task.Run(() => GetPrinters(token), token);
    internal static Task<PrintSubmission> SubmitAsync(PrintJob job, PrintDeliveryOptions options, PrinterCapabilityCache cache, CancellationToken token) =>
        Task.Run(() => Run(job, options, cache, token, null)!, CancellationToken.None);

    internal static IReadOnlyList<PrinterInfo> GetPrinters(CancellationToken token) => GetPrinterDetails(token).Select(printer => printer.Info).ToArray();

    private sealed record PrinterDetails(PrinterInfo Info, string PortName, string? Location);

    private static IReadOnlyList<PrinterDetails> GetPrinterDetails(CancellationToken token) {
        token.ThrowIfCancellationRequested();
        uint needed = 0;
        _ = Native.EnumPrinters(6, null, 2, IntPtr.Zero, 0, out needed, out _);
        if (needed == 0) {
            int error = Marshal.GetLastWin32Error();
            if (error != 0 && error != 122) throw new Win32Exception(error);
            return [];
        }
        if (needed > 16 * 1024 * 1024) throw new InvalidOperationException("Printer discovery exceeded its memory limit.");
        IntPtr buffer = Marshal.AllocHGlobal(checked((int)needed));
        try {
            if (!Native.EnumPrinters(6, null, 2, buffer, needed, out _, out uint returned)) throw new Win32Exception();
            uint characters = 0;
            _ = Native.GetDefaultPrinter(null, ref characters);
            string? defaultName = null;
            if (characters is > 0 and < 32768) {
                var name = new System.Text.StringBuilder((int)characters);
                if (Native.GetDefaultPrinter(name, ref characters)) defaultName = name.ToString();
            }
            var printers = new List<PrinterDetails>();
            int size = Marshal.SizeOf<Native.PrinterInfo2>();
            if (returned > needed / size) throw new InvalidOperationException("The printer list has invalid bounds.");
            for (int index = 0; index < returned; index++) {
                token.ThrowIfCancellationRequested();
                var info = Marshal.PtrToStructure<Native.PrinterInfo2>(IntPtr.Add(buffer, index * size));
                string name = Marshal.PtrToStringUni(info.PrinterName) ?? string.Empty;
                string port = Marshal.PtrToStringUni(info.PortName) ?? string.Empty;
                if (name.Length == 0) continue;
                bool file = port.Split(',').Any(value => value.Equals("PORTPROMPT:", StringComparison.OrdinalIgnoreCase) || value.Equals("FILE:", StringComparison.OrdinalIgnoreCase));
                printers.Add(new(new(name, string.Equals(name, defaultName, StringComparison.OrdinalIgnoreCase), file), port, Marshal.PtrToStringUni(info.Location)));
            }
            return printers.OrderByDescending(printer => printer.Info.IsDefault).ThenBy(printer => printer.Info.Name, StringComparer.OrdinalIgnoreCase).ToArray();
        } finally { Marshal.FreeHGlobal(buffer); }
    }

    internal static Task<PrintPreflight> ValidateAsync(PrintJob job, PrintDeliveryOptions options, PrinterCapabilityCache cache, CancellationToken token) =>
        Task.Run(() => Validate(job, options, cache, token), token);

    private static PrintPreflight Validate(PrintJob job, PrintDeliveryOptions options, PrinterCapabilityCache cache, CancellationToken token) {
        PrintPreflight? result = null;
        Run(job, options, cache, token, (duplex, area, ignored) =>
            result = PrintPreflight.Create(job, options, options.Printer, PrintValidation.WindowsDriver, duplex, ignored, area));
        return result!;
    }

    private static PrintSubmission? Run(PrintJob job, PrintDeliveryOptions options, PrinterCapabilityCache cache, CancellationToken token,
        Action<PrintDuplex, PrintArea?, IReadOnlyList<PrintSetting>>? inspect) {
        PrinterDetails details = FindPrinter(options.Printer, token);
        PrinterInfo printer = details.Info;
        string? output = ValidateOutput(job.SourcePath, printer, options.OutputFilePath);
        if (!cache.TryGet(options.Printer, out PrinterCapabilities capabilities)) {
            capabilities = WindowsPrinterSettings.BuildCapabilities(printer.Name, ReadDriverCapabilities(details, token));
            cache.Set(options.Printer, capabilities);
        }
        IReadOnlyList<PrintSheet> sheets = job.Plan.Sheets;
        WindowsJobSettings settings = WindowsJobSettings.Resolve(options, capabilities, job.Plan);
        if (inspect is null) settings.Ignored.ThrowIfExactRequired();
        // Printers feed every sheet the same way and many drivers, such as the IPP class driver, keep the first page's orientation for the
        // whole job. Sheets that only turn the paper are therefore rotated here instead; file printers still get each page's own orientation.
        bool turnSheets = !printer.RequiresOutputFile;
        int landscapeTurn = turnSheets ? Native.DeviceCapabilities(printer.Name, details.PortName, DcOrientation, IntPtr.Zero, IntPtr.Zero) : 0;
        bool singlePaper = sheets.All(sheet => SamePaper(sheet.PaperSize, sheets[0].PaperSize) || turnSheets && WindowsPrinterSettings.SameTurnedPaper(sheet.PaperSize, sheets[0].PaperSize));
        short driverCopies = WindowsPrinterSettings.DriverCopies(options.Copies, capabilities, singlePaper);
        if (!Native.OpenPrinter(printer.Name, out IntPtr printerHandle, IntPtr.Zero)) throw new Win32Exception();
        IntPtr mode = IntPtr.Zero, dc = IntPtr.Zero;
        int jobId = 0;
        bool completed = false, outputExisted = false;
        Native.AbortProcedure abort = (_, _) => !token.IsCancellationRequested;
        PrintTicketProvider? tickets = null;
        try {
            int modeBytes = Native.DocumentProperties(IntPtr.Zero, printerHandle, printer.Name, IntPtr.Zero, IntPtr.Zero, 0);
            if (modeBytes < 102 || modeBytes > 1024 * 1024) throw new InvalidOperationException("The printer did not return valid settings.");
            mode = Marshal.AllocHGlobal(modeBytes);
            if (Native.DocumentProperties(IntPtr.Zero, printerHandle, printer.Name, mode, IntPtr.Zero, 2) != 1) throw new Win32Exception();
            var driverDefaults = new byte[modeBytes];
            Marshal.Copy(mode, driverDefaults, 0, modeBytes);
            if (settings.MediaTypeId is not null && !WindowsPrinterSettings.HasMediaType(driverDefaults)) settings.Drop(PrintSettingKind.MediaType);
            // Finishings and borderless printing have no DEVMODE fields, and v4 drivers keep print quality only in their print ticket: the driver
            // merges these into its defaults from a print ticket, and every paper change below starts from those defaults, so they hold for the
            // whole job. A quality the ticket does not describe stays with dmPrintQuality.
            IReadOnlyList<WindowsPrintTicket.Selection> selections = [];
            if (settings.Finishings.Count > 0 || settings.Borderless || settings.Quality != PrintQuality.PrinterDefault) {
                tickets = PrintTicketProvider.TryOpen(printer.Name);
                bool described = false;
                if (tickets is not null) {
                    try {
                        selections = WindowsPrintTicket.Select(settings, tickets.GetCapabilities());
                        driverDefaults = ApplyTicket(tickets, driverDefaults, ref selections, out var refused);
                        // A quality the ticket cannot carry is still tried through dmPrintQuality.
                        foreach (WindowsPrintTicket.Selection selection in refused.Where(selection => selection.Kind != PrintSettingKind.Quality)) settings.Drop(selection);
                        described = true;
                    } catch (Exception error) when (error is COMException or System.Xml.XmlException or InvalidOperationException) {
                        selections = [];
                    }
                }
                if (!described) {
                    foreach (PrintFinishing finishing in settings.Finishings.ToArray()) settings.Drop(finishing);
                    settings.Drop(PrintSettingKind.Borderless);
                }
            }
            bool ticketQuality = WindowsPrintTicket.CarriesQuality(selections);
            WindowsPrinterSettings.DevModeRequest Request(OfficePageSize paper) => settings.Request(paper, driverCopies, capabilities, ticketQuality);
            void Configure(OfficePageSize paper) {
                ConfigureMode(mode, driverDefaults, printerHandle, printer.Name, () => Request(paper), settings);
                if (selections.Count > 0) VerifyTicket(tickets!, mode, modeBytes, ref selections, settings);
            }
            bool DriverTakes(out PrintSettingKind? refused) => TryConfigureMode(mode, driverDefaults, printerHandle, printer.Name, Request(sheets[0].PaperSize), out refused);
            if (driverCopies > 1 && !DriverTakes(out PrintSettingKind? refusedKind)) {
                // The driver declined to produce the copies, or a setting together with them: repeat the sheets instead when that keeps the setting.
                short declined = driverCopies;
                driverCopies = 1;
                if (refusedKind != PrintSettingKind.Copies && !DriverTakes(out _)) driverCopies = declined;
            }
            Configure(sheets[0].PaperSize);
            OfficePageSize currentPaper = sheets[0].PaperSize;
            dc = Native.CreateDC("WINSPOOL", printer.Name, null, mode);
            if (dc == IntPtr.Zero) throw GdiFailure("CreateDC");
            void ResetPaper(OfficePageSize paper) {
                Configure(paper);
                IntPtr reset = Native.ResetDC(dc, mode);
                if (reset == IntPtr.Zero) throw GdiFailure("ResetDC");
                dc = reset;
                if (jobId > 0 && Native.SetAbortProc(dc, abort) <= 0) throw GdiFailure("SetAbortProc");
                if (!FeedsPaper(dc, paper)) settings.DropPaper(paper);
            }
            if (!FeedsPaper(dc, currentPaper)) settings.DropPaper(currentPaper);
            int Cap(int key) => Native.GetDeviceCaps(dc, key);
            double x = 72d / Cap(LogPixelsX), y = 72d / Cap(LogPixelsY);
            var area = new PrintArea(Cap(PhysicalOffsetX) * x, Cap(PhysicalOffsetY) * y, Cap(8) * x, Cap(10) * y);
            // Every paper is tried before the job starts, so a setting or paper the driver does not take is known before anything prints.
            OfficePageSize[] others = WindowsPrinterSettings.DeviceLayout(sheets, turnSheets, landscapeTurn).Select(page => page.Device).Distinct().Skip(1).ToArray();
            foreach (OfficePageSize paper in others) {
                token.ThrowIfCancellationRequested();
                ResetPaper(paper);
            }
            if (others.Length > 0) ResetPaper(currentPaper);
            bool hasDuplex = (Marshal.ReadInt32(mode, WindowsPrinterSettings.DevModeFields) & WindowsPrinterSettings.FieldDuplex) != 0;
            PrintDuplex effectiveDuplex = capabilities.SupportsDuplex == false ? PrintDuplex.SingleSided
                : !hasDuplex ? PrintDuplex.PrinterDefault : Marshal.ReadInt16(mode, WindowsPrinterSettings.DevModeDuplex) switch {
                    1 => PrintDuplex.SingleSided, 2 => PrintDuplex.LongEdge, 3 => PrintDuplex.ShortEdge, _ => PrintDuplex.PrinterDefault
                };
            bool duplex = effectiveDuplex is PrintDuplex.LongEdge or PrintDuplex.ShortEdge;
            if (inspect != null) {
                inspect(effectiveDuplex, settings.Ignored.Contains(PrintSettingKind.Paper) ? null : area, settings.Ignored.ToList());
                return null;
            }
            settings.Ignored.ThrowIfExactRequired();
            // The one validated job ticket applies to every page. Mixed media and software copies
            // keep their per-page GDI settings and duplex separators.
            if (driverCopies == options.Copies && !settings.Ignored.Contains(PrintSettingKind.Paper) && sheets.All(sheet => SamePaper(sheet.PaperSize, currentPaper))) {
                tickets ??= PrintTicketProvider.TryOpen(printer.Name);
                if (tickets != null) {
                    var current = new byte[modeBytes];
                    Marshal.Copy(mode, current, 0, modeBytes);
                    byte[]? package = null, ticket = null;
                    try {
                        ticket = tickets.DevModeToTicket(current);
                        package = job.ComposeXps(options.MaxRasterDpi, token);
                    } catch (Exception error) when (error is OfficeLimitExceededException or COMException or System.Xml.XmlException or InvalidDataException or NotSupportedException or InvalidOperationException or ArgumentException) {
                        // Only preparation failed. No native job exists yet.
                        package = null;
                    }
                    if (package != null && ticket != null) {
                        using var target = new XpsTarget();
                        if (target.Send(job, options, package, ticket, output, token) is { } submission)
                            return submission with { IgnoredSettings = settings.Ignored.ToList() };
                    }
                }
            }
            if (Native.SetAbortProc(dc, abort) <= 0) throw GdiFailure("SetAbortProc");
            token.ThrowIfCancellationRequested();
            var info = new Native.DocInfo { Size = Marshal.SizeOf<Native.DocInfo>(), DocumentName = options.JobName, Output = output };
            outputExisted = output is not null && (File.Exists(output) || Directory.Exists(output));
            jobId = Native.StartDoc(dc, ref info);
            if (jobId <= 0) throw GdiFailure("StartDoc");
            int softwareCopies = options.Copies / driverCopies;
            var kept = new PrintSheetCache<PackedSheetPixels>(softwareCopies > 1 ? job.MaxContentBytes : 0);
            // A null sheet is the blank back side that starts each collated copy on a fresh physical sheet under duplex.
            var steps = new List<(PrintSheet? Sheet, bool First)>();
            for (int copy = 0; copy < softwareCopies; copy++) {
                foreach (PrintSheet sheet in sheets) steps.Add((sheet, copy == 0));
                if (duplex && sheets.Count % 2 != 0 && copy + 1 < softwareCopies) steps.Add((null, false));
            }
            (OfficePageSize Device, int QuarterTurns)[] layout = WindowsPrinterSettings.DeviceLayout(steps.Select(step => step.Sheet).ToArray(), turnSheets, landscapeTurn);
            bool keep = softwareCopies > 1;
            bool gray = job.Plan.ColorMode == PrintColorMode.Grayscale;
            // Sheets render a few ahead on other cores at the device resolution read now; a paper change that alters it renders again below.
            int deviceDpi = DeviceDpi(dc);
            double firstDpi = SheetDpi(deviceDpi, job, sheets[0], options.MaxRasterDpi);
            long sheetBytes = (long)PdfPrintRaster.GdiStride((int)Math.Ceiling(sheets[0].PaperSize.Width.ToPoints() / 72 * firstDpi), gray) *
                (long)Math.Ceiling(sheets[0].PaperSize.Height.ToPoints() / 72 * firstDpi);
            using var ahead = new PrintSheetPrefetcher<SheetPixels>(steps.Count, PrintSheetPrefetcher<SheetPixels>.DepthFor(sheetBytes, job.MaxContentBytes),
                (index, stop) => steps[index] is { Sheet: PrintSheet sheet, First: true }
                    ? PrepareSheet(job, sheet, SheetDpi(deviceDpi, job, sheet, options.MaxRasterDpi), gray, layout[index].QuarterTurns, kept, keep, stop)
                    : null, token);
            for (int index = 0; index < steps.Count; index++) {
                token.ThrowIfCancellationRequested();
                SheetPixels? prepared = ahead.Take(index);
                PrintSheet? sheet = steps[index].Sheet;
                if (sheet is null) {
                    if (Native.StartPage(dc) <= 0) throw GdiFailure("StartPage");
                    if (Native.EndPage(dc) <= 0) throw GdiFailure("EndPage");
                    continue;
                }
                (OfficePageSize device, int quarterTurns) = layout[index];
                if (!SamePaper(device, currentPaper)) {
                    ResetPaper(device);
                    currentPaper = device;
                }
                double dpi = SheetDpi(DeviceDpi(dc), job, sheet, options.MaxRasterDpi);
                SheetPixels pixels = prepared is not null && prepared.Dpi == dpi ? prepared : PrepareSheet(job, sheet, dpi, gray, quarterTurns, kept, keep, token);
                prepared = null;
                if (Native.StartPage(dc) <= 0) throw GdiFailure("StartPage");
                DrawPixels(dc, pixels, gray, device, !settings.IgnoresPaper(device));
                if (Native.EndPage(dc) <= 0) throw GdiFailure("EndPage");
            }
            token.ThrowIfCancellationRequested();
            if (Native.EndDoc(dc) <= 0) throw GdiFailure("EndDoc");
            completed = true;
            return new(printer.Name, jobId.ToString(CultureInfo.InvariantCulture), sheets.Count, options.Copies, output) {
                DeliveryFormat = PrintDeliveryFormat.Raster, IgnoredSettings = settings.Ignored.ToList()
            };
        } catch (Exception error) when (jobId > 0) {
            throw PrinterException.Uncertain(jobId.ToString(CultureInfo.InvariantCulture), error);
        } finally {
            if (dc != IntPtr.Zero) {
                if (jobId > 0 && !completed) _ = Native.AbortDoc(dc);
                _ = Native.DeleteDC(dc);
            }
            if (mode != IntPtr.Zero) Marshal.FreeHGlobal(mode);
            tickets?.Dispose();
            _ = Native.ClosePrinter(printerHandle);
            GC.KeepAlive(abort);
            // A file printer creates its output when the job starts; an aborted job leaves it empty.
            if (!completed && jobId > 0 && output is not null) PrintOutputFile.DiscardEmpty(output, outputExisted);
        }
    }

    private sealed record SheetPixels(byte[] Rows, int Width, int Height, double Dpi);

    private static int DeviceDpi(IntPtr dc) => Math.Min(Native.GetDeviceCaps(dc, LogPixelsX), Native.GetDeviceCaps(dc, LogPixelsY));

    /// <summary>The sheet's raster resolution: the device resolution within the caller and pixel limits.</summary>
    private static double SheetDpi(int deviceDpi, PrintJob job, PrintSheet sheet, double maximumDpi) =>
        PdfPrintRaster.ResolveDpi(deviceDpi, maximumDpi, sheet.PaperSize.Width.ToPoints(), sheet.PaperSize.Height.ToPoints(), job.MaxPixelsPerImage);

    /// <summary>
    /// Rasterizes one sheet to GDI bitmap rows without touching the device context, so it can run on another core while GDI spools
    /// earlier sheets. A sheet that a later software copy prints again is kept packed in <paramref name="kept"/>, so it renders once per job.
    /// </summary>
    private static SheetPixels PrepareSheet(PrintJob job, PrintSheet sheet, double dpi, bool gray, int quarterTurns,
        PrintSheetCache<PackedSheetPixels> kept, bool keep, CancellationToken token) {
        int key = sheet.SheetNumber * 4 + quarterTurns;
        if (kept.TryGet(key, out PackedSheetPixels packed) && packed.Dpi == dpi) return new(packed.Unpack(), packed.Width, packed.Height, dpi);
        OfficeRasterImage raster = job.RenderRaster(sheet.SheetNumber, dpi, job.MaxPixelsPerImage, token).Raster;
        byte[] rows = PdfPrintRaster.ToGdiRows(raster.PixelBuffer, raster.Width, raster.Height, gray, quarterTurns, token);
        int width = quarterTurns == 0 ? raster.Width : raster.Height, height = quarterTurns == 0 ? raster.Height : raster.Width;
        if (keep) {
            PackedSheetPixels packing = PackedSheetPixels.Pack(rows, width, height, dpi);
            kept.Add(key, packing, packing.PackedLength);
        }
        return new(rows, width, height, dpi);
    }

    /// <summary>Draws the sheet's rows, 24-bit color or 8-bit gray, over the whole physical page, or at its own size on paper of another size.</summary>
    private static void DrawPixels(IntPtr dc, SheetPixels sheet, bool gray, OfficePageSize paper, bool ownPaper) {
        var header = new Native.BitmapInfo {
            Size = 40, Width = sheet.Width, Height = -sheet.Height, Planes = 1, BitCount = (ushort)(gray ? 8 : 24),
            ImageSize = checked((uint)sheet.Rows.Length), ColorsUsed = gray ? 256u : 0u
        };
        (int x, int y, int width, int height) = WindowsPrinterSettings.PlaceSheet(paper, ownPaper, Native.GetDeviceCaps(dc, PhysicalWidth),
            Native.GetDeviceCaps(dc, PhysicalHeight), Native.GetDeviceCaps(dc, LogPixelsX), Native.GetDeviceCaps(dc, LogPixelsY));
        x -= Native.GetDeviceCaps(dc, PhysicalOffsetX);
        y -= Native.GetDeviceCaps(dc, PhysicalOffsetY);
        int drawn;
        if (gray) {
            var info = new Native.PaletteBitmapInfo { Header = header, Colors = GrayPalette };
            drawn = Native.StretchDIBits(dc, x, y, width, height, 0, 0, sheet.Width, sheet.Height, sheet.Rows, ref info, 0, 0x00CC0020);
        } else {
            drawn = Native.StretchDIBits(dc, x, y, width, height, 0, 0, sheet.Width, sheet.Height, sheet.Rows, ref header, 0, 0x00CC0020);
        }
        if (drawn == 0 || drawn == -1) throw GdiFailure("StretchDIBits");
    }

    private static readonly uint[] GrayPalette = Enumerable.Range(0, 256).Select(level => (uint)(level | level << 8 | level << 16)).ToArray();

    /// <summary>Names the failed GDI call; most print calls do not set the last error, which would otherwise read as success.</summary>
    private static Exception GdiFailure(string call) => WindowsPrinterSettings.GdiFailure(call, Marshal.GetLastWin32Error());

    private const int LogPixelsX = 88, LogPixelsY = 90, PhysicalWidth = 110, PhysicalHeight = 111, PhysicalOffsetX = 112, PhysicalOffsetY = 113;

    private static bool SamePaper(OfficePageSize first, OfficePageSize second) => WindowsPrinterSettings.SamePaper(first, second);

    private static string? ValidateOutput(string? sourcePath, PrinterInfo printer, string? outputPath) {
        if (!printer.RequiresOutputFile) {
            if (!(outputPath == null || string.IsNullOrWhiteSpace(outputPath))) throw new ArgumentException("This printer does not accept an output-file path.");
            return null;
        }
        if ((outputPath == null || string.IsNullOrWhiteSpace(outputPath))) throw new ArgumentException("Choose a new output file for this printer.");
        string output = OfficeIMO.Internal.OfficeStorageIdentity.GetLocalPath(outputPath)
            ?? throw new ArgumentException("A file printer requires a local output path.");
        output = Path.GetFullPath(output);
        if (sourcePath is not null && OfficeIMO.Internal.OfficeStorageIdentity.AreEquivalent(output, sourcePath)) throw new IOException("A print job cannot replace its source document.");
        if (File.Exists(output) || Directory.Exists(output)) throw new IOException("The print output already exists. Choose a new filename.");
        if (!Directory.Exists(Path.GetDirectoryName(output))) throw new DirectoryNotFoundException("The print output directory does not exist.");
        return output;
    }

    /// <summary>Configures the job's settings, dropping each one the driver does not accept.</summary>
    private static void ConfigureMode(IntPtr mode, byte[] driverDefaults, IntPtr printer, string name, Func<WindowsPrinterSettings.DevModeRequest> request,
        WindowsJobSettings settings) {
        while (!TryConfigureMode(mode, driverDefaults, printer, name, request(), out PrintSettingKind? rejected))
            if (rejected is not { } kind || !settings.Drop(kind)) throw new InvalidOperationException($"The printer driver did not accept the job's {rejected} setting.");
    }

    /// <summary>Starts from the driver defaults, applies the request, lets the driver merge it, and checks the merged result.</summary>
    private static bool TryConfigureMode(IntPtr mode, byte[] driverDefaults, IntPtr printer, string name,
        WindowsPrinterSettings.DevModeRequest request, out PrintSettingKind? rejected) {
        byte[] composed = (byte[])driverDefaults.Clone();
        WindowsPrinterSettings.ComposeDevMode(composed, request);
        Marshal.Copy(composed, 0, mode, composed.Length);
        if (Native.DocumentProperties(IntPtr.Zero, printer, name, mode, mode, 10) != 1) throw new Win32Exception();
        Marshal.Copy(mode, composed, 0, composed.Length);
        rejected = WindowsPrinterSettings.FindRejectedSetting(composed, request);
        return rejected is null;
    }

    /// <summary>Whether the device page has the paper's size and orientation.</summary>
    private static bool FeedsPaper(IntPtr dc, OfficePageSize paper) {
        int dpiX = Native.GetDeviceCaps(dc, LogPixelsX), dpiY = Native.GetDeviceCaps(dc, LogPixelsY);
        if (dpiX <= 0 || dpiY <= 0) throw new InvalidOperationException("The printer driver reported no resolution.");
        return Math.Abs(Native.GetDeviceCaps(dc, PhysicalWidth) * 72D / dpiX - paper.Width.ToPoints()) <= 3 &&
            Math.Abs(Native.GetDeviceCaps(dc, PhysicalHeight) * 72D / dpiY - paper.Height.ToPoints()) <= 3;
    }
}
