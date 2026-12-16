using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.ChartForgeX;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;
using PSWriteOffice.Services.Visuals;
using OfficeIMO.PowerPoint.ChartForgeX;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Adds a native picture from a local image, SVG or reusable visual, using the slide layout or explicit lengths.</summary>
/// <para>Coordinates use points or unit suffixes. Explicit coordinates, dimensions, grid columns or Slide select fixed placement. Otherwise the image flows through the shared slide layout. FocalPoint controls cover crops.</para>
/// <example><summary>Place a local image on the slide grid.</summary>
/// <code>PowerPointSlide -Title 'Evidence' {
///     PowerPointImage -Path ./evidence.png -Column 2 -Span 5 -Top 3cm -Height 5cm -AltText 'Deployment health'
/// }</code></example>
/// <example><summary>Reuse a converted visual without converting it again.</summary>
/// <code>$visual | PowerPointImage -Slide $slide -Left 36 -Top 54 -PassThru</code></example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointImage", DefaultParameterSetName = "Path")]
[OutputType(typeof(PowerPointImage))]
[Alias("PowerPointImage") ]
public sealed class AddOfficePowerPointImageCommand : OfficeVisualCommandBase {
    /// <summary>Accessible description for the visual or placed image.</summary>
    [Parameter]
    public string? AltText { get; set; }

    /// <inheritdoc />
    protected override string? VisualAlternativeText => AltText;

    /// <inheritdoc />
    protected override string AlternativeTextParameterName => nameof(AltText);

    /// <summary>Native slide or a one-based position in the current document; omitted inside PowerPointSlide.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Path")]
    [Parameter(ParameterSetName = "Visual"), PowerPointSlideTransformation]
    public PowerPointSlideSelector? Slide { get; set; }

    /// <summary>Literal local image path.</summary>
    [Parameter(Mandatory = true, Position = 0, ParameterSetName = "Path"), ValidateNotNullOrEmpty]
    public string? Path { get; set; }

    /// <summary>Visual artifact, OfficeVisualSource, prepared conversion or SVG path.</summary>
    [Parameter(Mandatory = true, ValueFromPipeline = true, ParameterSetName = "Visual"), ValidateNotNull]
    public object? InputObject { get; set; }

    /// <summary>Left position; numbers mean points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Left { get; set; }

    /// <summary>Top position; numbers mean points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Top { get; set; }

    /// <summary>One-based starting column in the native twelve-column slide grid.</summary>
    [Parameter, ValidateRange(1, 12)]
    public int? Column { get; set; }

    /// <summary>Number of grid columns occupied by the frame; defaults to twelve with Column.</summary>
    [Parameter, ValidateRange(1, 12)]
    public int? Span { get; set; }

    /// <summary>Center, Top, Bottom, Left, Right or fractional x,y coordinates kept in view by a cover crop.</summary>
    [Parameter, PowerPointFocalPointTransformation]
    public PowerPointFocalPoint FocalPoint { get; set; } = new(0.5, 0.5);

    /// <summary>Return the native editable picture.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        PowerPointImage? picture = null;
        var scope = PowerPointContentScope.Current;
        try {
            if (Width.HasValue && Width.Value <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(Width));
            if (Height.HasValue && Height.Value <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(Height));
            var target = PowerPointManualPlacement.Resolve(Slide);
            var horizontal = PowerPointManualPlacement.Horizontal(target.Slide, Left, Width, Column, Span);
            OfficeVisualConversionResult? visual = ParameterSetName == "Visual" ? ResolveVisual(InputObject!, nativePlacement: true) : null;
            string? path = Path == null ? null : OfficePath.ResolveInput(SessionState, Path, literal: true)[0];
            OfficeLength width = horizontal.Width ?? visual?.Width ?? OfficeLength.Points(200);
            OfficeLength height = Height ?? visual?.Height ?? OfficeLength.Points(150);
            OfficeLength left = horizontal.X ?? OfficeLength.Zero, top = Top ?? OfficeLength.Zero;
            picture = visual == null ? target.Slide.AddImage(path!, left, top, width, height)
                : target.Slide.AddVisualArtifact(visual, new OfficeRect(left, top, width, height));
            if (AltText != null) picture.AltText = AltText;
            if (Title != null) picture.AltTextTitle = Title;
            bool fixedPlacement = Slide != null || Column.HasValue || Span.HasValue
                || PowerPointManualPlacement.HasExplicitBounds(MyInvocation.BoundParameters.Keys);
            if (fixedPlacement && MyInvocation.BoundParameters.ContainsKey(nameof(FocalPoint))) {
                picture.Left = left; picture.Top = top; picture.Width = width; picture.Height = height;
                if (!picture.TryGetPixelSize(out int pixelWidth, out int pixelHeight))
                    throw new ArgumentException("The image dimensions are required for focal-point cropping.");
                picture.CropToFill(pixelWidth, pixelHeight, FocalPoint.X, FocalPoint.Y);
            }
            if (target.Scope != null) {
                if (fixedPlacement) target.Scope.TrackFixedFigure(picture);
                else target.Scope.AddFigure(new PowerPointLayoutImage(picture) {
                    FocalX = FocalPoint.X, FocalY = FocalPoint.Y
                }, picture);
            }
            if (PassThru) WriteObject(picture);
        } catch (Exception error) {
            picture?.Remove();
            if (error is PipelineStoppedException or ActionPreferenceStopException) throw;
            var record = OfficeError.Create(error, "invalid-argument", InputObject ?? (object?)Path, ErrorCategory.InvalidArgument);
            if (scope != null) ThrowTerminatingError(record);
            else WriteError(record);
        }
    }
}
