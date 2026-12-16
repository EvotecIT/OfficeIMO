using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.PowerPoint;

namespace PSWriteOffice.Cmdlets.PowerPoint;

/// <summary>Adds a native preset shape at physical coordinates or on the theme grid.</summary>
/// <example><summary>Draw a named status light.</summary>
/// <code>PowerPointSlide -Title 'Service health' {
///     PowerPointShape -Type Ellipse -Name 'Healthy' -FillColor Success -Left 2cm -Top 4cm -Width 2cm -Height 2cm
/// }</code></example>
/// <example>
///   <summary>Draw status lights for each service.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$services = Import-OfficeExcel -Path .\Reports\Ops-October.xlsx -Sheet 'Status'
/// New-OfficePowerPoint -Path .\Reports\Status-Board.pptx {
///     PowerPointSlide -Title 'Service status board' {
///         $lights = foreach ($service in $services) {
///             $color = switch ($service.State) { 'Healthy' { 'Success' } 'Degraded' { 'Warning' } default { 'Danger' } }
///             PowerPointShape -Type Ellipse -Name "Status-$($service.Name)" -FillColor $color -Left 2cm -Top 8cm -Width 2cm -Height 2cm -PassThru
///         }
///         $lights | Set-OfficePowerPointShapeLayout -Distribute Horizontal -ToSlide -Margin 2cm
///     }
/// }</code>
///   <para>Adds one named circle per service in its status color and spaces them evenly across the slide.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficePowerPointShape", DefaultParameterSetName = "Shape")]
[OutputType(typeof(PowerPointAutoShape))]
[Alias("PowerPointShape") ]
public sealed class AddOfficePowerPointShapeCommand : OfficeCmdlet {
    /// <summary>Gets or sets a native slide or one-based position; omission uses the current slide block.</summary>
    [Parameter(ValueFromPipeline = true, ParameterSetName = "Shape"), PowerPointSlideTransformation]
    public PowerPointSlideSelector? Slide { get; set; }
    /// <summary>Gets or sets the native preset geometry.</summary>
    [Parameter]
    public OfficePresetShapeType Type { get; set; } = OfficePresetShapeType.Rectangle;
    /// <summary>Gets or sets the native shape name.</summary>
    [Parameter]
    public string? Name { get; set; }
    /// <summary>Gets or sets the fill color or theme role; explicit null clears the local override.</summary>
    [Parameter, AllowNull, OfficeColorTransformation(AllowNull = true), ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? FillColor { get; set; }
    /// <summary>Gets or sets the stroke color or theme role; explicit null clears the local override.</summary>
    [Parameter, AllowNull, OfficeColorTransformation(AllowNull = true), ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? StrokeColor { get; set; }
    /// <summary>Gets or sets the stroke thickness; numbers mean points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? StrokeWidth { get; set; }
    /// <summary>Gets or sets the stroke dash pattern.</summary>
    [Parameter]
    public OfficeStrokeDashStyle? StrokeDashStyle { get; set; }
    /// <summary>Gets or sets the clockwise rotation in degrees.</summary>
    [Parameter]
    public double? Rotation { get; set; }
    /// <summary>Gets or sets the accessible description.</summary>
    [Parameter]
    public string? AltText { get; set; }
    /// <summary>Gets or sets the left coordinate; numbers mean points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Left { get; set; }
    /// <summary>Gets or sets the top coordinate; numbers mean points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Top { get; set; }
    /// <summary>Gets or sets the width; omission uses the native default.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Width { get; set; }
    /// <summary>Gets or sets the height; omission uses the native default.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Height { get; set; }
    /// <summary>Gets or sets the one-based theme grid column; explicit Left overrides its position.</summary>
    [Parameter, ValidateRange(1, 12)]
    public int? Column { get; set; }
    /// <summary>Gets or sets the number of grid columns; the default is twelve, and explicit Width overrides it.</summary>
    [Parameter, ValidateRange(1, 12)]
    public int? Span { get; set; }
    /// <summary>Gets or sets whether the live native shape is returned.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        PowerPointAutoShape? shape = null;
        try {
            if (Width is OfficeLength w && w <= OfficeLength.Zero || Height is OfficeLength h && h <= OfficeLength.Zero)
                throw new ArgumentException("Shape width and height must be positive.");
            var target = PowerPointManualPlacement.Resolve(Slide);
            var horizontal = PowerPointManualPlacement.Horizontal(target.Slide, Left, Width, Column, Span);
            shape = target.Slide.AddShape(Type, horizontal.X, Top, horizontal.Width, Height, Name);
            if (MyInvocation.BoundParameters.ContainsKey(nameof(FillColor))) shape.FillColor = FillColor;
            if (MyInvocation.BoundParameters.ContainsKey(nameof(StrokeColor))) shape.StrokeColor = StrokeColor;
            if (StrokeWidth.HasValue) shape.StrokeWidth = StrokeWidth;
            if (StrokeDashStyle.HasValue) shape.StrokeDashStyle = StrokeDashStyle;
            if (Rotation.HasValue) shape.Rotation = Rotation;
            if (AltText != null) shape.AltText = AltText;
            target.Scope?.TrackFixedFigure(shape);
            if (PassThru) WriteObject(shape);
        } catch (Exception error) {
            shape?.Remove();
            if (error is PipelineStoppedException or ActionPreferenceStopException) throw;
            if (PowerPointContentScope.Current != null)
                ThrowTerminatingError(OfficeError.Create(error, "powerpoint-shape-create-failed", Slide, ErrorCategory.InvalidArgument));
            if (error is ArgumentException argument) InvalidArgument(argument, Slide);
            else ItemError(error, "powerpoint-shape-create-failed", Slide);
        }
    }
}
