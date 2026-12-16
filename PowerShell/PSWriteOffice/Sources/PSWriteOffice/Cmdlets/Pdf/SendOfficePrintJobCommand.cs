using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
#if !FRAMEWORK
using OfficeIMO.Printing;
using OfficeIMO.Workflows;
#endif
using PSWriteOffice.Services.Pdf;
using System.Security;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Prints documents of any format OfficeIMO converts to PDF on the default printer, an installed queue or an IPP printer. Requires PowerShell 7.6 or newer.</summary>
/// <para>PDF files are printed directly; other documents are converted to PDF in memory first, and conversion warnings are written as warnings. Without PrinterName the document goes to the default printer.</para>
/// <para>Without PaperSize, sheets use the printer's own paper. A setting the printer does not support is left out, written as a warning and listed in the receipt's IgnoredSettings; RequireExactSettings refuses the job instead.</para>
/// <para>The returned receipt proves queue acceptance, not physical delivery. Follow it with Get-OfficePrintJob, and check the queue after an interrupted submission before retrying.</para>
/// <example><summary>Print a document on the default printer.</summary><prefix>PS&gt; </prefix>
/// <code>Send-OfficePrintJob -Path .\Report.pdf</code></example>
/// <example><summary>Print selected PDF pages as two pages per sheet.</summary><prefix>PS&gt; </prefix>
/// <code>Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer' -Page '1-3' -PagesPerSheet 2 -Duplex LongEdge</code></example>
/// <example><summary>Print a Word document to an IPP printer and wait for it to finish.</summary><prefix>PS&gt; </prefix>
/// <code>Send-OfficePrintJob -Path .\Letter.docx -PrinterName 'ipp://printer.local/ipp/print' | Get-OfficePrintJob -Wait</code></example>
/// <example><summary>Staple a report at the top left in high quality on a printer that asks for a password.</summary><prefix>PS&gt; </prefix>
/// <code>Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'ipps://printer.local/ipp/print' -Finishing StapleTopLeft -Quality High -Credential (Get-Credential)</code></example>
/// <example><summary>Print odd pages four to a sheet in grayscale.</summary><prefix>PS&gt; </prefix>
/// <code>Send-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer' -PageSubset Odd -PagesPerSheet 4 -Grayscale</code></example>
[Cmdlet(VerbsCommunications.Send, "OfficePrintJob", SupportsShouldProcess = true, DefaultParameterSetName = "Path")]
#if !FRAMEWORK
[OutputType(typeof(PrintSubmission))]
#endif
public sealed class SendOfficePrintJobCommand : OfficePrintCommandBase {
    /// <inheritdoc />
    protected override bool ValidateOnly => false;
}

/// <summary>Checks print settings against the printer and estimates physical sheets without printing the document. Requires PowerShell 7.6 or newer.</summary>
/// <para>The result lists every requested setting with the value the printer is expected to use, and IsIgnored for those it does not support.</para>
/// <example><summary>Check duplex support for a document.</summary><prefix>PS&gt; </prefix>
/// <code>Test-OfficePrintJob -Path .\Report.pdf -PrinterName 'Office printer' -Duplex LongEdge</code></example>
/// <example>
///   <summary>Check a draft before printing.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Test-OfficePrintJob -Path ./Draft.pdf -PrinterName Reception -Grayscale -Copies 2</code>
///   <para>Checks whether the selected printer can produce two grayscale copies.</para>
/// </example>
[Cmdlet(VerbsDiagnostic.Test, "OfficePrintJob", DefaultParameterSetName = "Path")]
#if !FRAMEWORK
[OutputType(typeof(PrintPreflight))]
#endif
public sealed class TestOfficePrintJobCommand : OfficePrintCommandBase {
    /// <inheritdoc />
    protected override bool ValidateOnly => true;
}

/// <summary>Common input and print settings for preflight and delivery.</summary>
public abstract class OfficePrintCommandBase : OfficePrinterCommandBase {
    /// <summary>When true the command may only query settings.</summary>
    protected abstract bool ValidateOnly { get; }

    /// <summary>Refuse the job, before anything is sent, when the printer does not support every setting.</summary>
    [Parameter] public SwitchParameter RequireExactSettings { get; set; }

    /// <summary>Local document to print: PDF or any format OfficeIMO converts to PDF.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path"), SupportsWildcards]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Literal document paths, including FileInfo.FullName.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath"), Alias("FullName", "PSPath")]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>Installed queue from Get-OfficePrinter, or an ipp:// or ipps:// printer URI. The default printer is used when omitted.</summary>
    [Parameter] [ValidateNotNullOrEmpty] public string? PrinterName { get; set; }
    /// <summary>Page selection such as 1-3,last.</summary>
    [Parameter, OfficePageSelectorTransformation] public OfficePageSelector? Page { get; set; }
    /// <summary>Source pages per sheet, in row-major order.</summary>
    [Parameter] [ValidateSet("1", "2", "4", "6", "9")] public int PagesPerSheet { get; set; } = 1;
    /// <summary>Keep all selected pages, or only odd or even original page numbers.</summary>
    [Parameter] [ValidateSet("All", "Odd", "Even")] public string PageSubset { get; set; } = "All";
    /// <summary>Print in grayscale, regardless of the device's color support. IPP printers and CUPS queues reached over IPP that list monochrome printing receive the vector PDF and convert it to gray themselves; others receive gray raster sheets.</summary>
    [Parameter] public SwitchParameter Grayscale { get; set; }
    /// <summary>With Grayscale, always send gray raster sheets, so the printout matches the preview pixel for pixel. Slower than letting the printer convert vector PDF. Windows queues receive grayscale jobs as raster sheets.</summary>
    [Parameter] public SwitchParameter RasterizeGrayscale { get; set; }
    /// <summary>Copies submitted to the queue.</summary>
    [Parameter] [ValidateRange(1, 100)] public int Copies { get; set; } = 1;
    /// <summary>Duplex setting.</summary>
    [Parameter] [ValidateSet("PrinterDefault", "SingleSided", "LongEdge", "ShortEdge")]
    public string Duplex { get; set; } = "PrinterDefault";
    /// <summary>Paper source identifier reported by Get-OfficePrinterCapability.</summary>
    [Parameter] public string? PaperSourceId { get; set; }
    /// <summary>New destination file for a Windows file printer.</summary>
    [Parameter] public string? OutputPath { get; set; }
    /// <summary>Highest resolution used when sheets are rasterized for delivery.</summary>
    [Parameter] [ValidateRange(72d, 600d)] public double Dpi { get; set; } = 300;
    /// <summary>Margin on every paper edge: points, or a length such as 10mm. Defaults to 18 points.</summary>
    [Parameter, OfficeLengthTransformation] public OfficeLength Margin { get; set; } = OfficeLength.Points(18);
    /// <summary>Left margin, when it differs from Margin.</summary>
    [Parameter, OfficeLengthTransformation] public OfficeLength? MarginLeft { get; set; }
    /// <summary>Top margin, when it differs from Margin.</summary>
    [Parameter, OfficeLengthTransformation] public OfficeLength? MarginTop { get; set; }
    /// <summary>Right margin, when it differs from Margin.</summary>
    [Parameter, OfficeLengthTransformation] public OfficeLength? MarginRight { get; set; }
    /// <summary>Bottom margin, when it differs from Margin.</summary>
    [Parameter, OfficeLengthTransformation] public OfficeLength? MarginBottom { get; set; }
    /// <summary>Paper orientation. When omitted, each sheet takes the orientation that places its pages largest, so two-up and six-up sheets of portrait pages print in landscape.</summary>
    [Parameter]
    public OfficePageOrientation? Orientation { get; set; }
    /// <summary>Scaling of source pages. CustomScalePercent selects Custom.</summary>
    [Parameter] [ValidateSet("Fit", "ActualSize", "Fill", "Custom")]
    public string ScaleMode { get; set; } = "Fit";
    /// <summary>Percentage of the pages' physical size. Pages larger than their slot are clipped.</summary>
    [Parameter] [ValidateRange(1d, 1000d)] public double CustomScalePercent { get; set; } = 100;
    /// <summary>Where pages smaller than their slot are placed.</summary>
    [Parameter] [ValidateSet("TopLeft", "Top", "TopRight", "Left", "Center", "Right", "BottomLeft", "Bottom", "BottomRight")]
    public string Alignment { get; set; } = "Center";
    /// <summary>Paper size. Defaults to the printer's own paper, or A4 when the printer reports none.</summary>
    [Parameter, OfficePageSizeTransformation(typeof(OfficePageSize)), ArgumentCompleter(typeof(OfficePdfPageSizeArgumentCompleter))]
    public OfficePageSize? PaperSize { get; set; }
    /// <summary>Finishing operations such as Staple, StapleTopLeft, Punch or FoldHalf. Get-OfficePrinterCapability lists those the printer offers, including those a Windows driver offers through its print ticket.</summary>
    [Parameter]
    [ValidateSet("Staple", "Punch", "SaddleStitch", "Fold", "StapleTopLeft", "StapleBottomLeft", "StapleTopRight", "StapleBottomRight",
        "StapleDualLeft", "StapleDualTop", "StapleDualRight", "StapleDualBottom", "PunchDualLeft", "PunchDualTop", "PunchDualRight", "PunchDualBottom",
        "PunchTripleLeft", "PunchTripleTop", "PunchTripleRight", "PunchTripleBottom", "PunchQuadLeft", "PunchQuadTop", "PunchQuadRight", "PunchQuadBottom",
        "FoldHalf", "FoldLetter", "FoldZ")]
    public string[] Finishing { get; set; } = Array.Empty<string>();

    /// <summary>Print quality the printer should use.</summary>
    [Parameter] [ValidateSet("PrinterDefault", "Draft", "Normal", "High")]
    public string Quality { get; set; } = "PrinterDefault";

    /// <summary>Media type identifier from Get-OfficePrinterCapability, such as photographic-glossy on IPP printers or a driver media code on Windows.</summary>
    [Parameter] public string? MediaTypeId { get; set; }

    /// <summary>Print to the paper edges. IPP printers that report zero margins accept it, and Windows drivers whose print ticket offers borderless pages.</summary>
    [Parameter] public SwitchParameter Borderless { get; set; }

    /// <summary>For a Windows queue whose printer accepts PDF over encrypted IPP, send it the PDF directly and use the driver only when that is not possible.</summary>
    [Parameter] public SwitchParameter PreferDirect { get; set; }

    /// <summary>Password for an encrypted PDF; printing permissions remain enforced.</summary>
    [Parameter]
    [OfficePasswordTransformation]
    public SecureString? Password { get; set; }
    /// <inheritdoc />
    protected override async Task ProcessRecordAsync() {
#if FRAMEWORK
        await Task.CompletedTask;
        throw new PlatformNotSupportedException("Printer delivery requires PowerShell 7.6 or newer.");
#else
        bool literal = ParameterSetName == "LiteralPath";
        var inputs = OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal);
        string? output = OutputPath == null ? null : PdfCommandUtilities.ResolvePath(this, OutputPath);
        if (output != null && inputs.Count != 1) throw new PSArgumentException("A file printer OutputPath requires one document.");
        // Every input is checked before the first job is submitted, so an invalid request never leaves a partial print run.
        if (Password != null && inputs.Any(input => !string.Equals(System.IO.Path.GetExtension(input), ".pdf", StringComparison.OrdinalIgnoreCase)))
            throw new PSArgumentException("Password applies only to PDF documents.", nameof(Password));
        var work = new System.Collections.Generic.List<string>();
        foreach (string input in inputs)
            if (ValidateOnly || ShouldProcess(PrinterName ?? "default printer", "Submit " + input + " as a print job")) work.Add(input);
        string? password = Password.ToPlainText();
        var service = CreatePrintService();
        foreach (string input in work) {
            PrintRequest request = PrintRequest.FromFile(input, PrinterName).WithConversion();
            request.PdfPassword = password;
            request.Layout = new PrintLayoutOptions {
                Pages = Page, PagesPerSheet = PagesPerSheet, Margin = Margin,
                MarginLeft = MarginLeft, MarginTop = MarginTop, MarginRight = MarginRight, MarginBottom = MarginBottom,
                Orientation = Orientation.HasValue ? Orientation.Value == OfficePageOrientation.Landscape ? PrintOrientation.Landscape : PrintOrientation.Portrait : PrintOrientation.Automatic,
                ScaleMode = MyInvocation.BoundParameters.ContainsKey(nameof(CustomScalePercent)) ? PrintScaleMode.Custom : (PrintScaleMode)Enum.Parse(typeof(PrintScaleMode), ScaleMode, true),
                CustomScalePercent = CustomScalePercent,
                Alignment = (PrintAlignment)Enum.Parse(typeof(PrintAlignment), Alignment, true),
                PageSubset = (PrintPageSubset)Enum.Parse(typeof(PrintPageSubset), PageSubset, true),
                ColorMode = Grayscale ? PrintColorMode.Grayscale : PrintColorMode.Color,
                PaperSize = PaperSize is { } paper ? new OfficePageSize(paper.Width, paper.Height) : null
            };
            PrintDeliveryOptions delivery = request.Delivery;
            delivery.Copies = Copies;
            delivery.Duplex = (PrintDuplex)Enum.Parse(typeof(PrintDuplex), Duplex, true);
            delivery.PaperSourceId = PaperSourceId;
            delivery.OutputFilePath = output;
            delivery.MaxRasterDpi = Dpi;
            delivery.RasterizeGrayscale = RasterizeGrayscale;
            delivery.Finishings = Finishing.Select(item => (PrintFinishing)Enum.Parse(typeof(PrintFinishing), item, true)).ToList();
            delivery.Quality = (PrintQuality)Enum.Parse(typeof(PrintQuality), Quality, true);
            delivery.MediaTypeId = MediaTypeId;
            delivery.Borderless = Borderless;
            delivery.RequireExactSettings = RequireExactSettings;
            delivery.PreferDirectDelivery = PreferDirect;
            if (ValidateOnly) {
                WriteObject(await service.PreflightAsync(request, CancelToken));
                continue;
            }
            PrintResult result = await service.PrintAsync(request, CancelToken);
            if (result.Conversion is { } conversion)
                foreach (OfficeDiagnostic diagnostic in conversion.Diagnostics)
                    if (diagnostic.Severity != OfficeDiagnosticSeverity.Information) WriteWarning(diagnostic.Message);
            foreach (string diagnostic in result.Diagnostics) WriteWarning(diagnostic);
            PrintSubmission receipt = result.Submission;
            foreach (PrintSetting setting in receipt.IgnoredSettings)
                WriteWarning("The printer does not support " + (setting.Attribute ?? setting.Kind.ToString()) + " " + setting.Requested + "; the job was printed without it.");
            if (receipt.CleanupWarning != null) WriteWarning(receipt.CleanupWarning);
            WriteObject(receipt);
        }
#endif
    }
}
