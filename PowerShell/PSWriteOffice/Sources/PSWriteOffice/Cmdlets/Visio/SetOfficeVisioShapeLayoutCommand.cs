using System.Collections;
using System.Management.Automation;
using OfficeIMO.Visio;
using OfficeIMO;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services.Visio;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Applies OfficeIMO Visio selection layout and layer operations to shapes.</summary>
/// <example>
///   <summary>Arrange keyed shapes in a horizontal stack.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeVisio -Path .\Layout.vsdx {
///     VisioShape -Key one -Text 'One'
///     VisioShape -Key two -Text 'Two'
///     Set-OfficeVisioShapeLayout -ShapeId one,two -HorizontalStack -HorizontalSpacing 0.4in
/// }</code>
///   <para>Resolves keyed shapes and applies a reusable OfficeIMO Visio layout operation.</para>
/// </example>
/// <example>
///   <summary>Arrange servers in a grid.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$servers = Import-OfficeCsv -Path .\Data\Servers.csv
/// New-OfficeVisio -Path .\Diagrams\Server-Grid.vsdx {
///     foreach ($server in $servers) {
///         VisioShape -Key $server.Name -Text $server.Name
///     }
///     Set-OfficeVisioShapeLayout -ShapeId $servers.Name -Grid -Columns 3 -HorizontalSpacing 0.5in -VerticalSpacing 0.4in
/// }</code>
///   <para>Places one shape per server, then lays them out in a three-column grid.</para>
/// </example>
[Cmdlet(VerbsCommon.Set, "OfficeVisioShapeLayout", DefaultParameterSetName = "Alignment")]
[OutputType(typeof(VisioShape))]
public sealed class SetOfficeVisioShapeLayoutCommand : PSCmdlet
{
    private readonly List<object> _input = new();

    /// <summary>Shapes, shape selections, or shape keys/ids to arrange.</summary>
    [Parameter(Position = 0, ValueFromPipeline = true)]
    public object? InputObject { get; set; }

    /// <summary>Page that owns the shapes. Optional inside OfficeVisio/VisioPage DSL scopes.</summary>
    [Parameter]
    public VisioPage? Page { get; set; }

    /// <summary>Shape keys or ids to resolve on the target page.</summary>
    [Parameter]
    public string[]? ShapeId { get; set; }

    /// <summary>Add selected shapes to this layer.</summary>
    [Parameter]
    public string? Layer { get; set; }

    /// <summary>Horizontal alignment inside the selected shapes' bounds.</summary>
    [Parameter(ParameterSetName = "Alignment")]
    public OfficeAlignment? HorizontalAlignment { get; set; }

    /// <summary>Vertical alignment inside the selected shapes' bounds.</summary>
    [Parameter(ParameterSetName = "Alignment")]
    public VisioVerticalAlignment? VerticalAlignment { get; set; }

    /// <summary>Distribute selected shapes along an axis.</summary>
    [Parameter(ParameterSetName = "Alignment")]
    public VisioDistributionAxis? Distribute { get; set; }

    /// <summary>Lay out selected shapes as a grid.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Grid")]
    public SwitchParameter Grid { get; set; }

    /// <summary>Lay out selected shapes as a horizontal stack.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "HorizontalStack")]
    public SwitchParameter HorizontalStack { get; set; }

    /// <summary>Lay out selected shapes as a vertical stack.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "VerticalStack")]
    public SwitchParameter VerticalStack { get; set; }

    /// <summary>Grid column count. Zero lets OfficeIMO choose a near-square grid.</summary>
    [Parameter(ParameterSetName = "Grid")]
    [ValidateRange(0, int.MaxValue)]
    public int Columns { get; set; }

    /// <summary>Horizontal spacing; a number means points for grid/stack layout.</summary>
    [Parameter(ParameterSetName = "Grid")]
    [Parameter(ParameterSetName = "HorizontalStack"), OfficeLengthTransformation]
    public OfficeLength HorizontalSpacing { get; set; } = OfficeLength.Inches(0.5);

    /// <summary>Vertical spacing; a number means points for grid/stack layout.</summary>
    [Parameter(ParameterSetName = "Grid")]
    [Parameter(ParameterSetName = "VerticalStack"), OfficeLengthTransformation]
    public OfficeLength VerticalSpacing { get; set; } = OfficeLength.Inches(0.5);

    /// <summary>Use the first selected shape as the grid origin instead of preserving the selection top-left.</summary>
    [Parameter(ParameterSetName = "Grid")]
    public SwitchParameter PreserveFirstShapeCenter { get; set; }

    /// <summary>Do not reroute internal connectors during OfficeIMO relayout.</summary>
    [Parameter(ParameterSetName = "Grid")]
    [Parameter(ParameterSetName = "HorizontalStack")]
    [Parameter(ParameterSetName = "VerticalStack")]
    public SwitchParameter NoRouteInternalConnectors { get; set; }

    /// <summary>Emit arranged shapes.</summary>
    [Parameter]
    public SwitchParameter PassThru { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        AddInput(InputObject);
    }

    /// <inheritdoc />
    protected override void EndProcessing()
    {
        if (HorizontalSpacing.ToPoints() < 0 || VerticalSpacing.ToPoints() < 0)
            throw new PSArgumentOutOfRangeException(nameof(HorizontalSpacing), HorizontalSpacing, "Layout spacing must be non-negative.");
        var page = Page ?? VisioDslContext.Current?.CurrentPage;
        var shapes = ResolveShapes(page);
        var selection = new VisioShapeSelection(shapes, page);

        if (!string.IsNullOrWhiteSpace(Layer))
        {
            if (page != null)
            {
                foreach (var shape in shapes)
                {
                    page.AddToLayer(Layer!, shape);
                }
            }
            else
            {
                selection.AddToLayer(Layer!);
            }
        }

        if (HorizontalAlignment.HasValue)
        {
            selection.Align(HorizontalAlignment.Value);
        }

        if (VerticalAlignment.HasValue)
        {
            selection.Align(VerticalAlignment.Value);
        }

        if (Distribute.HasValue)
        {
            selection.Distribute(Distribute.Value);
        }

        if (Grid.IsPresent)
        {
            selection.RelayoutAsGrid(new VisioSelectionLayoutOptions
            {
                Columns = Columns <= 0 ? null : Columns,
                HorizontalSpacing = HorizontalSpacing,
                VerticalSpacing = VerticalSpacing,
                PreserveTopLeft = !PreserveFirstShapeCenter.IsPresent,
                RouteInternalConnectors = !NoRouteInternalConnectors.IsPresent
            });
        }
        else if (HorizontalStack.IsPresent)
        {
            selection.RelayoutAsHorizontalStack(HorizontalSpacing, !NoRouteInternalConnectors.IsPresent);
        }
        else if (VerticalStack.IsPresent)
        {
            selection.RelayoutAsVerticalStack(VerticalSpacing, !NoRouteInternalConnectors.IsPresent);
        }

        if (PassThru.IsPresent)
        {
            WriteObject(shapes, enumerateCollection: true);
        }
    }

    private void AddInput(object? value)
    {
        if (value == null)
        {
            return;
        }

        if (value is PSObject psObject)
        {
            AddInput(psObject.BaseObject);
            return;
        }

        if (value is IEnumerable enumerable && value is not string)
        {
            foreach (var item in enumerable)
            {
                AddInput(item);
            }

            return;
        }

        _input.Add(value);
    }

    private List<VisioShape> ResolveShapes(VisioPage? page)
    {
        var shapes = new List<VisioShape>();

        if (ShapeId != null)
        {
            foreach (var shapeId in ShapeId)
            {
                shapes.Add(ResolveShapeReference(page, shapeId));
            }
        }

        foreach (var item in _input)
        {
            switch (item)
            {
                case VisioShape shape:
                    shapes.Add(shape);
                    break;
                case string reference:
                    shapes.Add(ResolveShapeReference(page, reference));
                    break;
                default:
                    throw new PSArgumentException("Input must contain VisioShape objects, VisioShapeSelection objects, or shape keys/ids.", nameof(InputObject));
            }
        }

        return shapes.Distinct().ToList();
    }

    private VisioShape ResolveShapeReference(VisioPage? page, string reference)
    {
        if (string.IsNullOrWhiteSpace(reference))
        {
            throw new PSArgumentException("Shape reference cannot be empty.", nameof(ShapeId));
        }

        var effectivePage = page ?? VisioDslContext.Current?.CurrentPage;
        if (effectivePage == null)
        {
            throw new PSArgumentException("Provide -Page or run inside a VisioPage DSL scope when resolving shape references.", nameof(Page));
        }

        var context = VisioDslContext.Current;
        if (context != null)
        {
            return context.ResolveShape(effectivePage, reference);
        }

        var shape = effectivePage.AllShapes().FirstOrDefault(candidate =>
            string.Equals(candidate.Id, reference, System.StringComparison.OrdinalIgnoreCase) ||
            string.Equals(candidate.Name, reference, System.StringComparison.OrdinalIgnoreCase) ||
            string.Equals(candidate.NameU, reference, System.StringComparison.OrdinalIgnoreCase));

        return shape ?? throw new PSInvalidOperationException($"Visio shape '{reference}' was not found on the target Visio page.");
    }
}
