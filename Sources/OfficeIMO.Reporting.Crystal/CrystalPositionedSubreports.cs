using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Attaches already validated native child invocations to positioned report sections.</summary>
internal sealed class CrystalPositionedSubreports {
    private readonly ReportLinkedDataPlan? _links;
    private readonly IReadOnlyList<CrystalSubreportInvocation> _invocations;
    private readonly Func<CrystalSubreportInvocation, ReportDataset?, ReportSection, (ReportDocument Definition, ReportLinkedNumber? Number)> _compileChild;
    private readonly IReadOnlyDictionary<int, DataTable> _savedData;

    internal CrystalPositionedSubreports(ReportLinkedDataPlan? links, IReadOnlyList<CrystalSubreportInvocation> invocations,
        Func<CrystalSubreportInvocation, ReportDataset?, ReportSection, (ReportDocument Definition, ReportLinkedNumber? Number)> compileChild, IReadOnlyDictionary<int, DataTable> savedData) {
        _links = links;
        _invocations = invocations;
        InvocationsByOffset = invocations.ToDictionary(invocation => invocation.RecordSpan.Offset);
        _compileChild = compileChild;
        _savedData = savedData;
    }

    internal IReadOnlyDictionary<int, CrystalSubreportInvocation> InvocationsByOffset { get; }

    internal ReportPositionedSubreports Compile(ReportSection section, ReportDataset parent, CancellationToken token) {
        if (_links is { Band: not ReportBandKind.PageHeader } && (_links.ParentDataset is not { FieldTypes: { } required } linkedParent || parent.Name != linkedParent.Name
            || parent.FieldTypes is not { } types || required.Any(field => !types.TryGetValue(field.Key, out var type) || type != field.Value))) {
            throw Unsupported("Report", "Linked subreport parent fields differ from the report dataset.");
        }
        var headers = section.PageBands?.FirstPageHeader.OfType<ReportPositionedBandItem>() ?? Enumerable.Empty<ReportPositionedBandItem>();
        var bands = headers.Concat(section.Items.SelectMany(item => item switch {
            ReportPositionedBandItem band => new[] { band },
            ReportPositionedDetails details => details.Bands,
            ReportPositionedGroupItem group => group.Details,
            _ => Array.Empty<ReportPositionedBandItem>()
        })).ToArray();
        var items = bands.SelectMany(band => band.Items.OfType<ReportSubreportItem>()).ToDictionary(item => item.Site);
        if (items.Count != _invocations.Count || _invocations.Any(invocation => !items.ContainsKey(invocation.Site))) {
            throw Unsupported("Report", "Linked subreport sites differ from the positioned report sections.");
        }

        ReportLinkedNumber? number = null;
        var children = new Dictionary<int, ReportDocument>();
        var knownLinks = _links?.Children.ToDictionary(link => link.Site);
        var independent = new List<ReportLinkedChild>();
        var saved = new Dictionary<ReportSubreportSite, DataTable>();
        var placements = new List<(ReportSubreportItem, ReportDocument)>();
        // A child's own print limit or invalid layout keeps its code; other failures make the child unsupported.
        try {
            foreach (var invocation in _invocations) {
                token.ThrowIfCancellationRequested();
                var item = items[invocation.Site];
                double width = item.PrintableWidth(section.MeasurementWidth);
                if (width <= 0 || item.Rectangle.Left + width > section.MeasurementWidth + .001) {
                    throw Unsupported(invocation.Site.ObjectName, "The subreport object exceeds the printable report width.");
                }
                if (!children.TryGetValue(invocation.Subdocument, out var definition)) {
                    (definition, number) = _compileChild(invocation, knownLinks?[invocation.Site].Definition.Dataset, section);
                    children.Add(invocation.Subdocument, definition);
                }
                if (knownLinks is null) {
                    if (definition.Datasets.Count != 1 || definition.Parameters.Count != 0) {
                        throw Unsupported(invocation.Site.ObjectName, "The independent report child must have one dataset and no parameters.");
                    }
                    var id = "Subdocument " + invocation.Subdocument.ToString(CultureInfo.InvariantCulture);
                    var child = new ReportLinkedChildDefinition(id, invocation.ReportName, definition.Datasets[0], definition.Parameters);
                    independent.Add(new ReportLinkedChild(item.Site, child, []));
                    if (_savedData.TryGetValue(invocation.Subdocument, out var rows)) saved.Add(item.Site, rows);
                }
                placements.Add((item, definition));
            }
            return new ReportPositionedSubreports(_links ?? new ReportLinkedDataPlan([], independent), placements, bands, saved,
                section.MeasurementWidth) { LinkedNumber = number };
        } catch (ReportException exception) when (exception.Code is not ("CRYSTAL_PRINT_UNSUPPORTED" or "CRYSTAL_PRINT_LIMIT"
            or "CRYSTAL_PRINT_INVALID" or CrystalDefinitionPayload.FormatKeyRequiredCode)) {
            throw Unsupported(exception.Location, exception.Message, exception);
        }
    }

    private static ReportException Unsupported(string location, string message, Exception? inner = null) =>
        new("CRYSTAL_PRINT_UNSUPPORTED", location, message, inner);
}
