using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using PSWriteOffice.Services.Visio;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Adds a basic shape to the current Visio page.</summary>
/// <example>
///   <summary>Add a labelled process box and a decision.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeVisio -Path .\Flow.vsdx {
///     VisioShape -Key intake -Text 'Intake' -Left 1in -Top 1in -Width 1.7in -Height 0.8in -FillColor '#E0F2FE'
///     VisioShape -Type Diamond -Key review -Text 'Approved?' -Left 4in -Top 1in -Width 1.2in -Height 1in
/// }</code>
///   <para>Adds two shapes and registers keys for later connector commands.</para>
/// </example>
/// <example>
///   <summary>Draw a deployment pipeline.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$stages = 'Build', 'Test', 'Staging', 'Production'
/// New-OfficeVisio -Path .\Diagrams\Pipeline.vsdx -Width 11in -Height 8.5in {
///     for ($i = 0; $i -lt $stages.Count; $i++) {
///         VisioShape -Key $stages[$i] -Text $stages[$i] -Left "$(0.5 + $i * 2.5)in" -Top 3in -Width 2in -Height 1in
///     }
///     for ($i = 1; $i -lt $stages.Count; $i++) {
///         VisioConnector -From $stages[$i - 1] -To $stages[$i]
///     }
/// }</code>
///   <para>Places one keyed box per stage from left to right on a landscape page and connects each stage to the next.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeVisioShape", DefaultParameterSetName = "Page")]
[OutputType(typeof(VisioShape))]
[Alias("VisioShape")]
public sealed class AddOfficeVisioShapeCommand : OfficeVisioShapeCmdlet {
    /// <summary>Text placed inside the shape.</summary>
    [Parameter(Position = 0, ParameterSetName = "Page")]
    public string? Text { get; set; }

    /// <summary>Shape geometry. Defaults to Rectangle.</summary>
    [Parameter]
    [ValidateSet(nameof(OfficePresetShapeType.Rectangle), nameof(OfficePresetShapeType.Ellipse), nameof(OfficePresetShapeType.Diamond),
        nameof(OfficePresetShapeType.Triangle), nameof(OfficePresetShapeType.Hexagon), nameof(OfficePresetShapeType.Pentagon),
        nameof(OfficePresetShapeType.Parallelogram), nameof(OfficePresetShapeType.Trapezoid), nameof(OfficePresetShapeType.FlowChartProcess),
        nameof(OfficePresetShapeType.FlowChartDecision))]
    public OfficePresetShapeType Type { get; set; } = OfficePresetShapeType.Rectangle;

    /// <inheritdoc />
    private protected override VisioShape CreateShape(VisioPage page, VisioDslContext? context) {
        OfficeLength width = Width ?? DefaultWidth, height = Height ?? DefaultHeight;
        return Type switch {
            OfficePresetShapeType.Ellipse => page.AddEllipse(Left, Top, width, height, Text),
            OfficePresetShapeType.Diamond => page.AddDiamond(Left, Top, width, height, Text),
            OfficePresetShapeType.Triangle => page.AddTriangle(Left, Top, width, height, Text),
            OfficePresetShapeType.Hexagon => page.AddHexagon(Left, Top, width, height, Text),
            OfficePresetShapeType.Pentagon => page.AddPentagon(Left, Top, width, height, Text),
            OfficePresetShapeType.Parallelogram => page.AddParallelogram(Left, Top, width, height, Text),
            OfficePresetShapeType.Trapezoid => page.AddTrapezoid(Left, Top, width, height, Text),
            OfficePresetShapeType.FlowChartProcess => page.AddProcess(Left, Top, width, height, Text),
            OfficePresetShapeType.FlowChartDecision => page.AddDecision(Left, Top, width, height, Text),
            _ => page.AddRectangle(Left, Top, width, height, Text)
        };
    }
}
