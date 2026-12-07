using System.Diagnostics;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    internal const int MaxPackageBytes = 128 * 1024 * 1024;

    internal sealed record Package(IReadOnlyList<(string File, byte[] Bytes)> Reports, byte[] Manifest, OfficeConversionReport Report);

    private sealed class PackagedChild(string name, ReportLinkedChild link, ReportSubreportItem item) {
        internal string Name { get; } = name;
        internal string File => Name + ".rdl";
        internal ReportLinkedChild Link { get; } = link;
        internal ReportSubreportItem Item { get; } = item;
        internal IReadOnlyDictionary<string, string> ParameterAliases { get; set; } = new Dictionary<string, string>();
        internal string ActiveParameter { get; set; } = string.Empty;
        internal string? RowParameter { get; set; }
        internal string? PrintDateParameter { get; set; }
        internal string? DataRefreshParameter { get; set; }
        internal string? Dataset { get; set; }
        internal string? ContextDataset { get; set; }
    }

    private IReadOnlyDictionary<ReportSubreportSite, PackagedChild>? _packageChildren;
    private PackagedChild? _packageChild;
    private XElement? _packageManifest;
    private readonly HashSet<ReportSubreportSite> _packagedSitesWritten = new();

    internal static Package BuildPackage(ReportDefinition definition, OfficeConversionLossPolicy lossPolicy, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(definition);
        if (lossPolicy is not (OfficeConversionLossPolicy.Allow or OfficeConversionLossPolicy.Block)) {
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        }
        token.ThrowIfCancellationRequested();
        const string mainFile = "Report.rdl";
        const string target = "RDL package";
        var timer = Stopwatch.StartNew();
        var children = new Dictionary<ReportSubreportSite, PackagedChild>();
        var reports = new List<(string File, byte[] Bytes)>();
        var diagnostics = new List<OfficeDiagnostic>();
        var manifest = new XElement("RdlPackage", new XAttribute("version", 1), new XAttribute("root", mainFile));
        long length = 0;
        byte[] manifestBytes;
        string currentFile = mainFile;
        try {
            RejectPageHeaderSubreports(definition);
            if (definition.PositionedSubreports is { } subreports) {
                if (definition.Sections.Count != 1) {
                    throw new ReportException("RDL_EXPORT_CRYSTAL_SUBREPORT_LAYOUT", "Report",
                        "The RDL package requires one positioned parent section.");
                }
                double parentWidth = definition.Sections[0].PrintableWidth;
                foreach (var (link, item, source) in subreports.Invocations()) {
                    token.ThrowIfCancellationRequested();
                    string name = "Subreport" + (children.Count + 1).ToString(CultureInfo.InvariantCulture);
                    var child = new PackagedChild(name, link, item);
                    currentFile = child.File;
                    var export = Build(InlineDefinition(source, item, parentWidth), lossPolicy, token, null, child);
                    AddReport(child.File, export.Bytes);
                    children.Add(link.Site, child);
                    diagnostics.AddRange(PartDiagnostics(child.File, export.Report));
                    manifest.Add(ManifestChild(child));
                }
            }
            currentFile = mainFile;
            var main = Build(definition, lossPolicy, token, children.Count == 0 ? null : children, null, manifest);
            AddReport(mainFile, main.Bytes);
            diagnostics.AddRange(main.Report.Diagnostics);
            currentFile = "Manifest.xml";
            manifestBytes = Serialize(manifest, token);
            CheckLength(currentFile, manifestBytes);
        } catch (ReportException exception) {
            throw Failure(definition, exception.Code, exception.Location, exception.Message, exception, target, diagnostics);
        } catch (OfficeConversionException exception) {
            diagnostics.AddRange(PartDiagnostics(currentFile, exception.Report));
            throw new OfficeConversionException(exception.Message, new OfficeConversionReport(definition.Profile,
                target, elapsed: timer.Elapsed, diagnostics: diagnostics), exception);
        } catch (Exception exception) when (OfficeIMO.Core.Internal.OfficeOutputLimit.Is(exception)) {
            throw Failure(definition, "RDL_EXPORT_LIMIT", currentFile, "The RDL package manifest exceeds the size limit.", exception, target, diagnostics);
        } catch (System.Xml.XmlException exception) {
            throw Failure(definition, "RDL_EXPORT_XML", currentFile, "The RDL package manifest contains invalid XML content.", exception, target, diagnostics);
        }
        return new Package(reports, manifestBytes, new OfficeConversionReport(definition.Profile, target, null, reports.Count,
            timer.Elapsed, diagnostics));

        void AddReport(string file, byte[] contents) {
            CheckLength(file, contents);
            reports.Add((file, contents));
        }

        void CheckLength(string file, byte[] contents) {
            length += contents.Length;
            if (length > MaxPackageBytes) {
                throw new ReportException("RDL_EXPORT_LIMIT", file, "The linked report definitions exceed the RDL package size limit.");
            }
        }
    }

    private static IEnumerable<OfficeDiagnostic> PartDiagnostics(string file, OfficeConversionReport report) =>
        report.Diagnostics.Select(finding => new OfficeDiagnostic(finding.Code, finding.Severity, finding.Message,
            finding.Location is null ? file : file + "/" + finding.Location, finding.Format, finding.LossKind));

    private static ReportDefinition InlineDefinition(ReportDefinition source, ReportSubreportItem item, double parentWidth) {
        if (source.PositionedSubreports is not null || source.Sections.Count != 1 ||
            source.Sections[0] is not { PageBands: { Header.Count: 0, Footer.Count: 0, HeaderRecordDataset: null } } section ||
            section.HasAnchoredDrawings || section.Items.OfType<ReportPositionedBandItem>().Any(band => band.PrintAtPageBottom)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SUBREPORT", item.Site.ObjectName,
                "The child requires an inline section without its own pagination, page furniture, or nested subreports.");
        }
        // The parent places the child within its printable width, so the child's own printer allowance does not apply.
        var inline = section with {
            Width = item.PrintableWidth(parentWidth), LeftMargin = 0, RightMargin = 0, TopMargin = 0, BottomMargin = 0,
            RightMarginOverlap = 0
        };
        return new ReportDefinition(source.Profile, source.Datasets, [inline], source.DefaultCulture, source.PrintDiagnostic, source.Parameters);
    }

    private static XElement ManifestChild(PackagedChild child) {
        var link = child.Link;
        return new XElement("Subreport", new XAttribute("name", child.Name), new XAttribute("file", child.File),
            new XAttribute("sourceId", link.Definition.Id), new XAttribute("sourceName", link.Definition.Name),
            new XAttribute("section", link.Site.SectionName), new XAttribute("sectionOrdinal", link.Site.SectionOrdinal),
            new XAttribute("object", link.Site.ObjectName), new XAttribute("band", link.Site.Band),
            new XAttribute("dataset", child.Dataset!), new XAttribute("activeParameter", child.ActiveParameter),
            child.RowParameter is null ? null : new XAttribute("detailRowParameter", child.RowParameter),
            child.PrintDateParameter is null ? null : new XAttribute("printDateParameter", child.PrintDateParameter),
            child.DataRefreshParameter is null ? null : new XAttribute("dataRefreshedAtParameter", child.DataRefreshParameter),
            child.ContextDataset is null ? null : new XAttribute("contextDataset", child.ContextDataset),
            link.Definition.Parameters.Select(parameter => ManifestParameter(parameter, child.ParameterAliases[parameter.Name])),
            link.Definition.SourceColumns.Select(field => new XElement("Field", new XAttribute("name", field.Key),
                new XAttribute("type", field.Value.FullName!))));
    }

    private static XElement ManifestParameter(ReportParameter parameter, string name) =>
        new("Parameter", new XAttribute("name", name), new XAttribute("sourceName", parameter.Name),
            new XAttribute("type", parameter.ValueType.FullName!),
            parameter.Minimum is double minimum ? new XAttribute("minimum", minimum) : null,
            parameter.Maximum is double maximum ? new XAttribute("maximum", maximum) : null,
            parameter.MaxLength is int length ? new XAttribute("maxLength", length) : null);

    private static XElement ManifestDataset(ReportDataset dataset, IReadOnlyDictionary<string, string>? aliases) =>
        new("Dataset", new XAttribute("name", dataset.Name), dataset.Fields.Select(field => new XElement("Field",
            new XAttribute("name", aliases is null ? field.Key : aliases[field.Key]), new XAttribute("column", field.Value),
            dataset.FieldTypes?.TryGetValue(field.Key, out Type? type) == true ? new XAttribute("type", type.FullName!) : null)));

    private void WriteChildRuntimeParameters(XElement root, PackagedChild child, PositionedBinding binding,
        HashSet<string> reserved, bool printDate) {
        child.ParameterAliases = binding.Parameters;
        child.Dataset = binding.Dataset.Name;
        child.PrintDateParameter = printDate ? binding.PrintDateName : null;
        child.DataRefreshParameter = binding.DataRefreshName;
        child.ActiveParameter = ReserveEnvironmentParameter("OfficeIMOActive", reserved);
        var parameters = root.Element(_ns + "ReportParameters");
        if (parameters is null) {
            parameters = new XElement(_ns + "ReportParameters");
            root.Add(parameters);
        }
        AddParameter(child.ActiveParameter, "Boolean");
        if (child.Link.Site.Band == ReportBandKind.Detail) {
            child.RowParameter = ReserveEnvironmentParameter("OfficeIMODetailRow", reserved);
            AddParameter(child.RowParameter, "Integer");
        }

        void AddParameter(string name, string type) => parameters.Add(new XElement(_ns + "ReportParameter", new XAttribute("Name", name),
            new XElement(_ns + "DataType", type), new XElement(_ns + "Prompt", name), new XElement(_ns + "Hidden", true)));
    }

    private void WriteChildContext(XElement root, XElement section, PackagedChild child, string source) {
        string dataset = _names.Add("OfficeIMOContext") ? "OfficeIMOContext" : AnonymousName("OfficeIMOContext");
        child.ContextDataset = dataset;
        XNamespace designer = RdlReader.DesignerNamespace;
        root.Element(_ns + "DataSets")!.Add(new XElement(_ns + "DataSet", new XAttribute("Name", dataset),
            RdlLocalBinding.CreateQuery(_ns, source), new XElement(_ns + "Fields",
                new XElement(_ns + "Field", new XAttribute("Name", "Active"), new XElement(_ns + "DataField", "Active"),
                    new XElement(designer + "TypeName", "System.Boolean")))));
        // ReportViewer omits an entire subreport if all its datasets are empty, even when the child has a static heading.
        // Keep this one-row, application-bound context outside the business dataset and its calculations.
        string name = AnonymousName("ChildContext");
        var paragraph = WritePositionedParagraph([new XElement(_ns + "TextRun",
            new XElement(_ns + "Value", $"=First(Fields!Active.Value, {VbString(dataset)})"))], ReportTextAlignment.Left);
        var body = section.Element(_ns + "Body")!;
        var items = body.Element(_ns + "ReportItems");
        if (items is null) {
            items = new XElement(_ns + "ReportItems");
            body.AddFirst(items);
        }
        items.Add(new XElement(_ns + "Textbox",
            new XAttribute("Name", name), new XElement(_ns + "Paragraphs", paragraph),
            new XElement(_ns + "Visibility", new XElement(_ns + "Hidden", true)),
            new XElement(_ns + "DataElementOutput", "NoOutput"), WriteRectangle(new ReportRectangle(0, 0, 1, 1), name)));
    }
}
