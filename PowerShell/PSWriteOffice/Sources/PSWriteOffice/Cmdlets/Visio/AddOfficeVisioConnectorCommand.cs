using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using PSWriteOffice.Foundation;
using OfficeIMO.Visio;
using PSWriteOffice.Services.Visio;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Adds a connector between two Visio shapes.</summary>
/// <example>
///   <summary>Connect two keyed shapes.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeVisio -Path .\Flow.vsdx {
///     VisioShape -Key source -Text 'Source' -Left 1in -Top 1in
///     VisioShape -Key target -Text 'Target' -Left 4in -Top 1in
///     VisioConnector -From source -To target -Kind Elbow -EndArrow Triangle -Label 'sync'
/// }</code>
///   <para>Adds a routed connector between shapes registered in the current DSL scope.</para>
/// </example>
/// <example>
///   <summary>Draw an integration with right-angle routing.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeVisio -Path .\Diagrams\Integration.vsdx {
///     VisioShape -Key crm -Text 'CRM' -Left 0.5in -Top 1in
///     VisioShape -Key bus -Text 'Service bus' -Left 3.25in -Top 3in
///     VisioShape -Key erp -Text 'ERP' -Left 6in -Top 1in
///     VisioConnector -From crm -To bus -Kind Elbow -FromSide Bottom -ToSide Left -Label 'Customer events' -EndArrow Triangle
///     VisioConnector -From bus -To erp -Kind Elbow -FromSide Right -ToSide Bottom -Label 'Orders' -EndArrow Triangle
/// }</code>
///   <para>Connects shapes side to side with right-angle connectors, labels and arrowheads.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeVisioConnector", DefaultParameterSetName = "Page")]
[OutputType(typeof(VisioConnector))]
[Alias("VisioConnector") ]
public sealed class AddOfficeVisioConnectorCommand : PSWriteOffice.Cmdlets.OfficeMutationCmdlet {

    /// <summary>Target page. Optional inside <c>VisioPage</c> or <c>OfficeVisio</c>.</summary>
    [Parameter(ValueFromPipeline = true)]
    public VisioPage? Page { get; set; }

    /// <summary>Source shape object or a registered key, id or name.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Page")]
    public object From { get; set; } = null!;
    /// <summary>Target shape object or a registered key, id or name.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Page")]
    public object To { get; set; } = null!;

    /// <summary>Line geometry: Straight, Elbow or Curved. Omit to let Visio route the connector dynamically.</summary>
    [Parameter]
    public OfficeConnectorKind? Kind { get; set; }

    /// <summary>Preferred source shape side.</summary>
    [Parameter]
    public VisioSide FromSide { get; set; } = VisioSide.Auto;

    /// <summary>Preferred target shape side.</summary>
    [Parameter]
    public VisioSide ToSide { get; set; } = VisioSide.Auto;

    /// <summary>Connector label.</summary>
    [Parameter]
    public string? Label { get; set; }

    /// <summary>Line color or semantic role resolved through the default Office theme.</summary>
    [Parameter]
    [OfficeColorTransformation, ArgumentCompleter(typeof(OfficeColorCompleter))]
    public OfficeColor? StrokeColor { get; set; }

    /// <summary>Line width. A number means points.</summary>
    [Parameter, OfficeLengthTransformation]
    public OfficeLength? StrokeWidth { get; set; }

    /// <summary>Line dash style.</summary>
    [Parameter]
    public OfficeStrokeDashStyle? StrokeDashStyle { get; set; }

    /// <summary>Arrowhead at the start of the connector.</summary>
    [Parameter]
    public OfficeLineMarkerKind? StartArrow { get; set; }

    /// <summary>Arrowhead at the end of the connector.</summary>
    [Parameter]
    public OfficeLineMarkerKind? EndArrow { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var context = VisioDslContext.Current;
        var page = Page ?? (context ?? VisioDslContext.Require(this)).RequirePage();
        var fromShape = ResolveShapeInput(context, page, From);
        var toShape = ResolveShapeInput(context, page, To);

        var connector = page.AddConnector(fromShape, toShape, new VisioConnectorOptions {
            Kind = Kind,
            StartSide = FromSide,
            EndSide = ToSide,
            StartArrow = StartArrow,
            EndArrow = EndArrow,
            StrokeColor = StrokeColor?.Resolve(OfficeTheme.Default),
            StrokeWidth = StrokeWidth,
            StrokeDashStyle = StrokeDashStyle,
            Label = string.IsNullOrWhiteSpace(Label) ? null : Label
        });
        WritePassThru(connector);
    }

    private VisioShape ResolveShapeInput(VisioDslContext? context, VisioPage page, object input) {
        object value = input is PSObject wrapped ? wrapped.BaseObject : input;
        if (value is VisioShape shape) {
            if (!page.AllShapes().Contains(shape)) throw new PSArgumentException("The connector shape must belong to its target page.");
            return shape;
        }
        if (value is string key) return ResolveShape(context, page, key);
        throw new PSArgumentException("From and To accept a VisioShape or a shape key, id or name.");
    }

    private VisioShape ResolveShape(VisioDslContext? context, VisioPage page, string value) {
        if (context != null) {
            return context.ResolveShape(page, value);
        }

        var shape = page.AllShapes().FirstOrDefault(candidate =>
            string.Equals(candidate.Id, value, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(candidate.Name, value, StringComparison.OrdinalIgnoreCase) ||
            string.Equals(candidate.NameU, value, StringComparison.OrdinalIgnoreCase));

        return shape ?? throw new PSInvalidOperationException($"Visio shape '{value}' was not found on the target page.");
    }
}
