using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Attaches already validated native child invocations to positioned report sections.</summary>
internal sealed class CrystalPositionedSubreports {
    private readonly ReportLinkedDataPlan _links;
    private readonly IReadOnlyDictionary<ReportSubreportSite, CrystalSubreportInvocation> _sites;
    private readonly Func<CrystalSubreportInvocation, ReportDataset, ReportDefinition> _compileChild;

    internal CrystalPositionedSubreports(ReportLinkedDataPlan links, IReadOnlyList<CrystalSubreportInvocation> invocations,
        Func<CrystalSubreportInvocation, ReportDataset, ReportDefinition> compileChild) {
        _links = links;
        _sites = invocations.ToDictionary(invocation => invocation.Site);
        InvocationsByOffset = invocations.ToDictionary(invocation => invocation.RecordSpan.Offset);
        _compileChild = compileChild;
    }

    internal IReadOnlyDictionary<int, CrystalSubreportInvocation> InvocationsByOffset { get; }

    internal ReportPositionedSubreports Compile(ReportSection section, ReportDataset parent, CancellationToken token) {
        if (_links.ParentDataset is not { FieldTypes: { } required } linkedParent || parent.Name != linkedParent.Name
            || parent.FieldTypes is not { } types || required.Any(field => !types.TryGetValue(field.Key, out var type) || type != field.Value)) {
            throw Unsupported("Report", "Linked subreport parent fields differ from the report dataset.");
        }
        var bands = section.Items.SelectMany(item => item switch {
            ReportPositionedBandItem band => new[] { band },
            ReportPositionedDetails details => details.Bands,
            ReportPositionedGroupItem group => group.Details,
            _ => Array.Empty<ReportPositionedBandItem>()
        }).ToArray();
        var items = bands.SelectMany(band => band.Items.OfType<ReportSubreportItem>()).ToDictionary(item => item.Site);
        if (items.Count != _sites.Count || _sites.Keys.Any(site => !items.ContainsKey(site))) {
            throw Unsupported("Report", "Linked subreport sites differ from the positioned report sections.");
        }

        var children = new Dictionary<int, ReportDefinition>();
        var placements = new List<(ReportSubreportItem, ReportDefinition)>();
        foreach (var link in _links.Children) {
            token.ThrowIfCancellationRequested();
            var invocation = _sites[link.Site];
            var item = items[link.Site];
            if (item.Rectangle.Left + item.Rectangle.Width > section.MeasurementWidth + .001) {
                throw Unsupported(link.Site.ObjectName, "The linked object exceeds the printable report width.");
            }
            if (!children.TryGetValue(invocation.Subdocument, out var definition)) {
                definition = _compileChild(invocation, link.Definition.Dataset);
                children.Add(invocation.Subdocument, definition);
            }
            placements.Add((item, definition));
        }
        try {
            return new ReportPositionedSubreports(_links, placements, bands);
        } catch (ReportException exception) {
            throw Unsupported(exception.Location, exception.Message, exception);
        }
    }

    private static ReportException Unsupported(string location, string message, Exception? inner = null) =>
        new("CRYSTAL_PRINT_UNSUPPORTED", location, message, inner);
}
