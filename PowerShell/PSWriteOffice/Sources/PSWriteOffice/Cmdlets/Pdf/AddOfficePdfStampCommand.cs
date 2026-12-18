using System.Management.Automation;
using System.Security;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Stamps text, images, native canvas content or a PDF page onto existing PDFs.</summary>
/// <example>
///   <summary>Stamp text on every page</summary>
///   <code>Add-OfficePdfStamp -Path .\Report.pdf -OutputPath .\Report-Reviewed.pdf -Text 'REVIEWED'</code>
///   <para>Writes a copy of the PDF with REVIEWED across each page.</para>
/// </example>
/// <example>
///   <summary>Place a logo on selected pages</summary>
///   <code>Add-OfficePdfStamp -Path .\Proposals\Contoso-Proposal.pdf -OutputPath .\Proposals\Contoso-Proposal-Branded.pdf -ImagePath .\Branding\Logo.png -Width 2.5cm -Page '1-2' -X 17cm -Y 27cm</code>
///   <para>Adds a small logo in the top-right corner of the first two pages only.</para>
/// </example>
/// <example>
///   <summary>Underlay a letterhead page</summary>
///   <code>Add-OfficePdfStamp -Path .\Letters\Renewal-Notice.pdf -OutputPath .\Letters\Renewal-Notice-Letterhead.pdf -OverlayPath .\Branding\Letterhead.pdf -OverlayPage 1 -Fit Cover -Behind</code>
///   <para>Places page 1 of a letterhead PDF behind every page of a generated letter.</para>
/// </example>
/// <example>
///   <summary>Draw on a canvas for each page</summary>
///   <code>Add-OfficePdfStamp -Path .\Scans\Delivery-Notes.pdf -OutputPath .\Scans\Delivery-Notes-Numbered.pdf -Content {
///     param($canvas, $page)
///     PdfCanvasText "Delivery notes - $($page.PageNumber)/$($page.PageCount)" -Left 1.25cm -Top 1cm -Size 9pt
/// }</code>
///   <para>Runs a canvas callback per page to write a footer label with the page number into a document that has none.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePdfStamp", DefaultParameterSetName = "TextDocument", SupportsShouldProcess = true)]
[OutputType(typeof(PdfDocument), typeof(FileInfo))]
public sealed partial class AddOfficePdfStampCommand : PSCmdlet, IDisposable {
    private readonly CancellationTokenSource _stop = new();
    private readonly List<string> _files = new();
    private readonly List<PdfDocument> _documents = new();
    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (ParameterSetName.EndsWith("Document", StringComparison.Ordinal)) {
            _documents.Add(Document ?? OfficeDocumentContext.Find<PdfDocument>() ??
                throw new PSArgumentException("Supply Document or use an enclosing Open-OfficePdf block."));
        } else {
            bool literal = ParameterSetName.Contains("LiteralPath");
            _files.AddRange(OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal));
        }
    }
    /// <inheritdoc />
    protected override void EndProcessing() {
        string mode = ParameterSetName.StartsWith("Text", StringComparison.Ordinal) ? "Text" :
            ParameterSetName.StartsWith("Image", StringComparison.Ordinal) ? "Image" :
            ParameterSetName.StartsWith("Content", StringComparison.Ordinal) ? "Content" : "Page";
        foreach (var document in _documents) {
            _stop.Token.ThrowIfCancellationRequested();
            if (!ShouldProcess("PDF document", "Add " + mode.ToLowerInvariant() + " stamp")) continue;
            Stamp(document, mode, null);
            if (PassThru.IsPresent) WriteObject(document);
        }
        if (_files.Count == 0) return;
        var work = PdfFileCommandInputs.Resolve(this, null, _files.ToArray(), OutputPath, OutputDirectory, NoClobber.IsPresent);
        var read = ReadPolicy(LoadOptions, Password, nameof(IgnorePermissionRestrictions));
        foreach (var item in work) {
            _stop.Token.ThrowIfCancellationRequested();
            if (!ShouldProcess(item.Output, "Save PDF with " + mode.ToLowerInvariant() + " stamp")) continue;
            using var source = PdfDocument.Load(item.Input, read, _stop.Token);
            Stamp(source, mode, read);
            source.Save(item.Output, new PdfSaveOptions { FileConflict = NoClobber.IsPresent ? OfficeFileConflictPolicy.Fail : OfficeFileConflictPolicy.Replace }, _stop.Token);
            if (PassThru.IsPresent) WriteObject(new FileInfo(item.Output));
        }
    }
    private void Stamp(PdfDocument document, string mode, PdfLoadOptions? read) {
        // Behind content without a position is a watermark centered on each page.
        if (Behind.IsPresent && X is null && Y is null && mode is "Text" or "Image") {
            Watermark(document, mode, read);
            return;
        }
        if (mode == "Text") {
            var options = new PdfTextStampOptions { X = X, Y = Y, RotationDegrees = Rotation,
                BehindContent = Behind.IsPresent, Opacity = Opacity };
            if (Size.HasValue) options.FontSize = Size.Value;
            if (Color.HasValue) options.Color = Color.Value;
            if (Page != null) options.PageNumbers = Page.Resolve(document.GetPageLayouts(read, _stop.Token).Count).ToArray();
            document.Stamp.Text(Text!, options, _stop.Token);
            return;
        }
        if (mode == "Image") {
            var options = new PdfImageStampOptions { X = X, Y = Y, Width = Width, Height = Height,
                RotationDegrees = Rotation, BehindContent = Behind.IsPresent, Opacity = Opacity };
            if (Page != null) options.PageNumbers = Page.Resolve(document.GetPageLayouts(read, _stop.Token).Count).ToArray();
            string image = ResolveOne(ImagePath!);
            using var stream = File.OpenRead(image);
            document.Stamp.Image(stream, options, _stop.Token);
            return;
        }
        if (mode == "Content") {
            PdfCreateOptions? rendering = null;
            if (ConfigureRendering != null) { rendering = new PdfCreateOptions(); ConfigureRendering.Invoke(rendering); }
            var options = new PdfCanvasStampOptions { BehindContent = Behind.IsPresent, Opacity = Opacity,
                TargetPages = Page, RenderingOptions = rendering };
            var transform = OfficeTransform.RotateDegrees(Rotation).Then(OfficeTransform.Translate(X?.ToPoints() ?? 0D, Y?.ToPoints() ?? 0D));
            document.Stamp.Content((canvas, page) => canvas.Effect(transform, 1D, nested => {
                _stop.Token.ThrowIfCancellationRequested();
                using (PdfCanvasDslContext.Enter(nested, page)) Content!.Invoke(nested, page);
            }), options, _stop.Token);
            return;
        }
        var overlayRead = ReadPolicy(OverlayLoadOptions, OverlayPassword, nameof(IgnoreOverlayPermissionRestrictions));
        var overlay = new PdfPageOverlayOptions { SourcePageNumber = OverlayPage, Fit = Fit,
            HorizontalAlignment = HorizontalAlignment,
            VerticalAlignment = VerticalAlignment == OfficeTextVerticalAlignment.Top ? OfficeTextVerticalAlignment.Top :
                VerticalAlignment == OfficeTextVerticalAlignment.Bottom ? OfficeTextVerticalAlignment.Bottom : OfficeTextVerticalAlignment.Center,
            X = X?.ToPoints(), Y = Y?.ToPoints(), Width = Width?.ToPoints(), Height = Height?.ToPoints(),
            Opacity = Opacity, RotationDegrees = Rotation, BehindContent = Behind.IsPresent, SourceReadOptions = overlayRead,
            TargetPages = Page };
        string path = ResolveOne(OverlayPath!);
        if (Behind.IsPresent) document.Stamp.UnderlayPage(path, overlay, _stop.Token);
        else document.Stamp.OverlayPage(path, overlay, _stop.Token);
    }
    private void Watermark(PdfDocument document, string mode, PdfLoadOptions? read) {
        var layouts = document.GetPageLayouts(read, _stop.Token);
        var pages = Page is null ? layouts : Page.Resolve(layouts.Count).Select(number => layouts[number - 1]).ToList();
        PdfWatermarkOptions watermark;
        if (mode == "Text") {
            watermark = new PdfWatermarkOptions {
                Text = Text!,
                FontSize = Size ?? OfficeLength.Points(24D),
                // The smallest target page bounds the box, so it fits every target page and the requested size is never scaled down.
                Width = OfficeLength.Points(pages.Min(page => page.VisualWidth)),
                Height = OfficeLength.Points(pages.Min(page => page.VisualHeight))
            };
        } else {
            string imagePath = ResolveOne(ImagePath!);
            long maximum = new PdfImageStampOptions().MaxEncodedImageBytes;
            if (new FileInfo(imagePath).Length > maximum)
                throw new InvalidDataException("The image is larger than " + maximum + " bytes.");
            byte[] image = File.ReadAllBytes(imagePath);
            watermark = PdfWatermarkOptions.FromImage(image);
            if (Width is { } width) watermark.Width = width;
            if (Height is { } height) watermark.Height = height;
        }
        watermark.BehindContent = true;
        watermark.RotationDegrees = Rotation;
        watermark.Opacity = Opacity;
        watermark.TargetPages = Page;
        watermark.Color = Color ?? OfficeColor.FromNormalizedRgb(0.5D, 0.5D, 0.5D);
        document.Stamp.Watermark(watermark, _stop.Token);
    }
    private string ResolveOne(string value) => OfficePath.ResolveInput(SessionState, value, literal: true)[0];
    private PdfLoadOptions? ReadPolicy(PdfLoadOptions? options, SecureString? password, string ignoreName) {
        var result = PdfCommandUtilities.CreateReadOptions(options, password);
        if (OfficeSwitch.Get(MyInvocation.BoundParameters, ignoreName) is bool ignore)
            result = PdfCommandUtilities.WithPermissionPolicy(result, ignore ? PdfPermissionPolicy.IgnoreRestrictions : PdfPermissionPolicy.Enforce);
        return result;
    }
    /// <inheritdoc />
    protected override void StopProcessing() => _stop.Cancel();
    /// <summary>Releases this invocation's cancellation source.</summary>
    public void Dispose() => _stop.Dispose();
}
