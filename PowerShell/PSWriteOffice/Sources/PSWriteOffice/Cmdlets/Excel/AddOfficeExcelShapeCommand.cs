using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Excel;

namespace PSWriteOffice.Cmdlets.Excel;

/// <summary>Draws a native preset shape or text box at a worksheet cell or over a range.</summary>
/// <para>A cell uses a one-cell anchor; a range uses a two-cell anchor and sets the size. Numbers mean points and unit suffixes are accepted. Without colors the shape is drawn unfilled and without an outline.</para>
/// <example><summary>Add a status badge.</summary>
/// <code>ExcelSheet 'Summary' { ExcelShape -Address B2 -Type RoundRectangle -Text 'On track' -FillColor Gold -Width 4cm -Height 1cm }</code></example>
/// <example><summary>Add a note box over a range.</summary>
/// <code>ExcelShape -Document $book -Sheet Summary -Address E2:H6 -TextBox -Text 'Revenue grew 12%' -FillColor White -StrokeColor Navy</code></example>
/// <example><summary>Add a banner with a top-to-bottom gradient.</summary>
/// <code>ExcelShape -Address B8:F10 -Text 'Q3' -GradientColor White, SteelBlue -GradientAngle 90</code></example>
[Cmdlet(VerbsCommon.Add, "OfficeExcelShape", DefaultParameterSetName = "Default")]
[Alias("ExcelShape")]
[OutputType(typeof(ExcelShape))]
public sealed class AddOfficeExcelShapeCommand : OfficeCmdlet {
    /// <summary>Workbook to modify outside the Excel DSL.</summary>
    [Parameter(ValueFromPipeline = true)]
    public ExcelDocument? Document { get; set; }

    /// <summary>Sheet name, one-based position or native worksheet belonging to Document.</summary>
    [Parameter()]
    [OfficeSheetTransformation]
    public OfficeSheetSelector? Sheet { get; set; }

    /// <summary>A1 cell or range; defaults to A1. A range sets the shape size.</summary>
    [Parameter()]
    [ValidateNotNullOrEmpty]
    public string Address { get; set; } = "A1";

    /// <summary>Native preset geometry; defaults to a rectangle.</summary>
    [Parameter()]
    public OfficePresetShapeType Type { get; set; } = OfficePresetShapeType.Rectangle;

    /// <summary>Mark the shape as an Excel text box.</summary>
    [Parameter()]
    public SwitchParameter TextBox { get; set; }

    /// <summary>Shape text; each line starts a new paragraph.</summary>
    [Parameter(Position = 0)]
    public string? Text { get; set; }

    /// <summary>Drawing name in Excel's selection pane.</summary>
    [Parameter()]
    public string? Name { get; set; }

    /// <summary>Accessible description.</summary>
    [Parameter()]
    public string? AltText { get; set; }

    /// <summary>Solid fill color or theme role.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? FillColor { get; set; }

    /// <summary>Two or more colors for an evenly spaced linear gradient fill; replaces FillColor.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor[]? GradientColor { get; set; }

    /// <summary>Gradient direction in degrees, clockwise from left to right; 90 runs top to bottom.</summary>
    [Parameter()]
    public double GradientAngle { get; set; }

    /// <summary>Outline color or theme role.</summary>
    [Parameter, OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? StrokeColor { get; set; }

    /// <summary>Outline thickness; numbers mean points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? StrokeWidth { get; set; }

    /// <summary>Outline dash pattern; defaults to a solid line.</summary>
    [Parameter()]
    public OfficeStrokeDashStyle StrokeDashStyle { get; set; } = OfficeStrokeDashStyle.Solid;

    /// <summary>Clockwise rotation in degrees.</summary>
    [Parameter()]
    public double Rotation { get; set; }

    /// <summary>Shape width; numbers are points and explicit units are accepted.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Width { get; set; }

    /// <summary>Shape height; numbers are points and explicit units are accepted.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? Height { get; set; }

    /// <summary>Horizontal text alignment.</summary>
    [Parameter()]
    public OfficeAlignment TextAlignment { get; set; } = OfficeAlignment.Left;

    /// <summary>Vertical text position in the shape.</summary>
    [Parameter()]
    public OfficeTextVerticalAlignment TextVerticalAlignment { get; set; } = OfficeTextVerticalAlignment.Top;

    /// <summary>Movement and resizing behavior of a range anchor.</summary>
    [Parameter()]
    public ExcelDrawingPlacement Placement { get; set; } = ExcelDrawingPlacement.MoveAndSize;

    /// <summary>Return the native editable ExcelShape.</summary>
    [Parameter()]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        try {
            ExcelSheet sheet = ExcelSheetResolver.ResolveTarget(this, Document, Sheet);
            var options = new ExcelShapeOptions {
                ShapeType = Type, TextBox = TextBox, Text = Text, Name = Name, AltText = AltText,
                Fill = GradientColor is { Length: > 0 }
                    ? OfficeShapeFill.LinearGradient(GradientAngle, GradientColor)
                    : FillColor.HasValue ? OfficeShapeFill.Solid(FillColor.Value) : null,
                StrokeColor = StrokeColor, StrokeDashStyle = StrokeDashStyle, Rotation = Rotation, Width = Width, Height = Height,
                TextAlignment = TextAlignment, TextVerticalAlignment = TextVerticalAlignment, Placement = Placement
            };
            if (StrokeWidth.HasValue) options.StrokeWidth = StrokeWidth.Value;
            ExcelShape shape = sheet.AddShape(Address, options);
            if (PassThru) WriteObject(shape);
        } catch (Exception error) when (error is ArgumentException) {
            InvalidArgument((ArgumentException)error, Address);
        }
    }
}
