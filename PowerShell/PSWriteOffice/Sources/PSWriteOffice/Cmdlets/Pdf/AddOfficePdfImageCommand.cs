using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.ChartForgeX;
using OfficeIMO.Pdf;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Pdf;
using PSWriteOffice.Services.Visuals;
using OfficeIMO.Pdf.ChartForgeX;

namespace PSWriteOffice.Cmdlets.Pdf;

/// <summary>Adds a raster image or reusable native visual to PDF content.</summary>
/// <example>
///   <summary>Insert an image</summary>
///   <code>New-OfficePdf -Path .\Diagram.pdf {
///     PdfImage .\Images\Network-Topology.png
/// }</code>
///   <para>Adds a PNG at its natural size, scaled down to fit the page width when needed.</para>
/// </example>
/// <example>
///   <summary>Brand a report with a logo and screenshot</summary>
///   <code>New-OfficePdf -Path .\Reports\Portal-Launch.pdf {
///     Set-OfficePdfHeader {
///         PdfImage .\Branding\Logo.png -Height 1cm
///     }
///     PdfHeading 'Customer portal launch'
///     PdfImage .\Images\Portal-Home.png -Width 14cm -Alignment Center -AltText 'Portal home page with the new navigation bar'
/// }</code>
///   <para>Places a fixed-size logo in the header and a centered screenshot with alternative text in the body.</para>
/// </example>
/// <example>
///   <summary>Embed a prebuilt visual</summary>
///   <code>$svg = Get-Content -Path .\Images\Org-Chart.svg -Raw
/// $visual = ConvertTo-OfficeVisual -InputObject $svg -AltText 'Organization chart'
/// New-OfficePdf -Path .\Reports\Org-Chart.pdf {
///     PdfHeading 'Organization'
///     PdfImage -InputObject $visual -Width 16cm -Alignment Center
/// }</code>
///   <para>Converts SVG text into a visual and adds it to the flow, for diagrams produced by other tools.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePdfImage", DefaultParameterSetName = "Path")]
[Alias("PdfImage")]
[OutputType(typeof(PdfDocument))]
public sealed class AddOfficePdfImageCommand : OfficeVisualCommandBase {
    /// <summary>Image file to add.</summary>
    [Parameter(ParameterSetName = "Path", Mandatory = true, Position = 0)]
    [Parameter(ParameterSetName = "DocumentPath", Mandatory = true, Position = 0)]
    public string? Path { get; set; }
    /// <summary>Horizontal alignment of the image.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentPath")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public OfficeAlignment? Alignment { get; set; }
    /// <summary>Alternative text for screen readers and tagged PDF output.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentPath")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public string? AltText { get; set; }
    /// <summary>URL the image links to.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentPath")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public string? Link { get; set; }
    /// <summary>Description of the link for assistive technology.</summary>
    [Parameter(ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentPath")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public string? LinkContents { get; set; }
    /// <summary>Image or visual object to add instead of a file.</summary>
    [Parameter(ParameterSetName = "InputObject", Mandatory = true, ValueFromPipeline = true)]
    [Parameter(ParameterSetName = "DocumentInputObject", Mandatory = true, ValueFromPipeline = true)]
    public object? InputObject { get; set; }
    /// <summary>Space before the image.</summary>
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    [OfficeLengthTransformation]
    public OfficeLength? SpacingBefore { get; set; }
    /// <summary>Space after the image.</summary>
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    [OfficeLengthTransformation]
    public OfficeLength? SpacingAfter { get; set; }
    /// <summary>Live PDF document; omission uses the enclosing PDF content block.</summary>
    [Parameter(ParameterSetName = "DocumentPath", Mandatory = true)]
    [Parameter(ParameterSetName = "DocumentInputObject", Mandatory = true)]
    public PdfDocument? Document { get; set; }
    /// <summary>Return the PDF document.</summary>
    [Parameter(ParameterSetName = "DocumentPath")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override string? VisualAlternativeText => AltText;
    /// <summary>How SVG images are placed: PreserveVector keeps vector content, RasterizeWhenNeeded draws a raster image when the SVG can't stay vector.</summary>
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public new OfficeVisualSvgPolicy SvgPolicy { get => base.SvgPolicy; set => base.SvgPolicy = value; }
    /// <summary>Points per image pixel when the image has no physical size.</summary>
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public new double PointsPerPixel { get => base.PointsPerPixel; set => base.PointsPerPixel = value; }
    /// <summary>Largest number of SVG elements accepted before the image is refused.</summary>
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public new int? MaxSvgElements { get => base.MaxSvgElements; set => base.MaxSvgElements = value; }
    /// <summary>Largest SVG viewport width or height accepted before the image is refused.</summary>
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public new double? MaxSvgViewportDimension { get => base.MaxSvgViewportDimension; set => base.MaxSvgViewportDimension = value; }
    /// <summary>Largest SVG viewport area, in pixels, accepted before the image is refused.</summary>
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public new long? MaxSvgViewportPixelCount { get => base.MaxSvgViewportPixelCount; set => base.MaxSvgViewportPixelCount = value; }
    /// <summary>Identifier of the visual, used to find it again in the document.</summary>
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public new string? Id { get => base.Id; set => base.Id = value; }
    /// <summary>Title of the visual.</summary>
    [Parameter(ParameterSetName = "InputObject")]
    [Parameter(ParameterSetName = "DocumentInputObject")]
    public new string? Title { get => base.Title; set => base.Title = value; }
    /// <inheritdoc />
    protected override void ProcessRecord() {
        var cell = Document == null ? OfficeDocumentContext.Find<PdfCellContent>() : null;
        if (InputObject != null) {
            var visual = ResolveVisual(InputObject, nativePlacement: true);
            if (Width.HasValue || Height.HasValue) {
                OfficeLength width = Width ?? visual.Width * (Height!.Value.ToPoints() / visual.Height.ToPoints());
                visual = visual.WithSize(width, Height, OfficeImageFit.Stretch);
            }
            if (cell != null) {
                if (visual.PlacementFormat == OfficeImageFormat.Svg)
                    throw new PSNotSupportedException("Native PDF table-cell images require a raster placement; this vector visual needs a native drawing cell.");
                cell.Images.Add(new PdfTableCellImage(visual.PlacementBytes, visual.Width, visual.Height,
                    new PdfImageStyle { AltText = AltText ?? visual.AltText }, Link, LinkContents));
                return;
            }
            var target = ParameterSetName == "DocumentInputObject" ? "DocumentInputObject" : "DocumentPath";
            var result = PdfCommandUtilities.ComposeContent(this, Document, ParameterSetName, target,
                content => content.VisualArtifact(visual, Alignment, SpacingBefore, SpacingAfter,
                    AltText == null ? null : new PdfDrawingStyle { AltText = AltText }, Link, LinkContents));
            if (PassThru && result != null) WriteObject(result);
            return;
        }
        string path = OfficePath.ResolveInput(SessionState, Path!, literal: true)[0];
        var bytes = PdfImageDocumentSource.FromFile(path).ToBytes();
        var info = OfficeImageReader.Identify(bytes, path);
        if (info.Width <= 0 || info.Height <= 0) throw new PSArgumentException("The image has no usable intrinsic dimensions.");
        var widthLength = Width ?? (Height.HasValue ? OfficeLength.Points(Height.Value.ToPoints() * info.Width / info.Height) : OfficeLength.Inches(info.Width / info.DpiX));
        var heightLength = Height ?? OfficeLength.Points(widthLength.ToPoints() * info.Height / info.Width);
        if (cell != null) {
            cell.Images.Add(new PdfTableCellImage(bytes, widthLength, heightLength, new PdfImageStyle { AltText = AltText }, Link, LinkContents));
            return;
        }
        var document = PdfCommandUtilities.ComposeContent(this, Document, ParameterSetName, "DocumentPath",
            content => content.Image(bytes, widthLength, heightLength, new PdfImageStyle { Alignment = Alignment ?? OfficeAlignment.Left, AltText = AltText }, Link, LinkContents));
        if (PassThru && document != null) WriteObject(document);
    }
}
