using System.Management.Automation;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using PSWriteOffice.Services.Visio;

namespace PSWriteOffice.Cmdlets.Visio;

/// <summary>Adds a stencil shape to the current Visio page.</summary>
/// <example>
///   <summary>Add built-in flowchart stencil shapes.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeVisio -Path .\StencilFlow.vsdx -UseMastersByDefault {
///     Import-OfficeVisioStencilCatalog -BuiltIn Flowchart -Name Flow -Default
///     VisioStencilShape -Catalog Flow -Stencil process -Key intake -Text 'Intake' -Left 1in -Top 1in
/// }</code>
///   <para>Registers a built-in catalog and places a stencil shape on the active page.</para>
/// </example>
/// <example>
///   <summary>Draw a flowchart from registered stencils.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>New-OfficeVisio -Path .\Diagrams\Ticket-Triage.vsdx -UseMastersByDefault {
///     Import-OfficeVisioStencilCatalog -BuiltIn Flowchart -Name Flow -Default
///     VisioStencilShape 'flow.start-end' -Key new -Text 'Ticket raised' -Left 0.5in -Top 2in
///     VisioStencilShape 'flow.decision' -Key p1 -Text 'Priority 1?' -Left 3.25in -Top 2in
///     VisioStencilShape 'flow.process' -Key page -Text 'Page on-call' -Left 6in -Top 2in
///     VisioStencilShape 'flow.process' -Key queue -Text 'Add to queue' -Left 3.25in -Top 4.25in
///     VisioConnector -From new -To p1
///     VisioConnector -From p1 -To page -Label 'Yes'
///     VisioConnector -From p1 -To queue -Label 'No'
/// }</code>
///   <para>Registers the flowchart catalog as the default, then places stencil shapes by ID.</para>
/// </example>
[Cmdlet(VerbsCommon.Add, "OfficeVisioStencilShape", DefaultParameterSetName = "Catalog")]
[OutputType(typeof(VisioShape))]
[Alias("VisioStencilShape")]
public sealed class AddOfficeVisioStencilShapeCommand : OfficeVisioShapeCmdlet {
    private const string BuiltInParameterSet = "BuiltIn";

    /// <summary>A stencil catalog object or a name registered in the current Visio block.</summary>
    [Parameter(ParameterSetName = "Catalog")]
    public object? Catalog { get; set; }

    /// <summary>Built-in OfficeIMO stencil catalog containing the shape.</summary>
    [Parameter(Mandatory = true, ParameterSetName = BuiltInParameterSet)]
    public OfficeVisioBuiltInStencilCatalog BuiltIn { get; set; } = OfficeVisioBuiltInStencilCatalog.All;

    /// <summary>Stencil id, name, master name, keyword, alias, or tag.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public string Stencil { get; set; } = string.Empty;

    /// <summary>Text placed inside the shape. Omit to use the stencil display name.</summary>
    [Parameter(Position = 1)]
    public string? Text { get; set; }

    /// <inheritdoc />
    private protected override VisioShape CreateShape(VisioPage page, VisioDslContext? context) {
        var catalog = ResolveCatalog(context);
        var stencil = catalog.Get(Stencil);
        var id = string.IsNullOrWhiteSpace(Key) ? CreateUniqueShapeId(page, stencil.Id) : Key!;
        return Width.HasValue || Height.HasValue
            ? page.AddStencilShape(catalog, Stencil, Left, Top, Width ?? stencil.DefaultWidth, Height ?? stencil.DefaultHeight, Text, id)
            : page.AddStencilShape(catalog, Stencil, Left, Top, Text, id);
    }

    private VisioStencilCatalog ResolveCatalog(VisioDslContext? context) {
        object? value = Catalog is PSObject wrapped ? wrapped.BaseObject : Catalog;
        if (value is VisioStencilCatalog supplied) return supplied;
        if (value != null && value is not string) throw new PSArgumentException("Catalog accepts a VisioStencilCatalog or a registered name.");
        string? name = value as string;

        if (ParameterSetName == BuiltInParameterSet) {
            return VisioStencilCommandUtilities.GetBuiltInCatalog(BuiltIn);
        }

        if (context != null) {
            return context.ResolveStencilCatalog(name);
        }

        return string.IsNullOrWhiteSpace(name)
            ? VisioStencils.All
            : throw new PSInvalidOperationException("A named stencil catalog can only be resolved inside New-OfficeVisio.");
    }

    private static string CreateUniqueShapeId(VisioPage page, string baseId) {
        string stem = string.IsNullOrWhiteSpace(baseId) ? "stencil" : baseId.Trim();
        var existingIds = page.AllShapes()
            .Select(shape => shape.Id)
            .Where(id => !string.IsNullOrWhiteSpace(id))
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        if (!existingIds.Contains(stem)) {
            return stem;
        }

        for (int index = 2; ; index++) {
            string candidate = stem + "-" + index.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (!existingIds.Contains(candidate)) {
                return candidate;
            }
        }
    }

}
