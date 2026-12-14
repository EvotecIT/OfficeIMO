using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private const double MaxSizePoints = 160 * 72;
    private static readonly UTF8Encoding Utf8 = new(false, true);
    private static readonly Regex Identifier = new(@"\A\p{L}[\p{L}\p{M}\p{Nd}_]*\z", RegexOptions.CultureInvariant);
    private readonly HashSet<string> _names = new(StringComparer.Ordinal);
    private readonly List<OfficeDiagnostic> _diagnostics = new();
    private readonly XNamespace _ns;
    private readonly string _version;
    private readonly CancellationToken _token;
    private int _anonymousCount;

    private RdlWriter(string version, CancellationToken token) {
        _version = version;
        _ns = RdlReader.NamespaceRoot + version + "/01/reportdefinition";
        _token = token;
    }

    internal static (byte[] Bytes, OfficeConversionReport Report) Build(ReportDocument definition,
        OfficeLossPolicy lossPolicy, CancellationToken cancellationToken) =>
        Build(definition, lossPolicy, cancellationToken, null, null);

    private static (byte[] Bytes, OfficeConversionReport Report) Build(ReportDocument definition,
        OfficeLossPolicy lossPolicy, CancellationToken cancellationToken,
        IReadOnlyDictionary<ReportSubreportSite, PackagedChild>? children, PackagedChild? child, XElement? packageManifest = null) {
        ArgumentNullException.ThrowIfNull(definition);
        if (lossPolicy is not (OfficeLossPolicy.Fail or OfficeLossPolicy.Report)) {
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        }
        cancellationToken.ThrowIfCancellationRequested();
        var timer = Stopwatch.StartNew();
        string version = definition.Profile switch {
            "RDL-2008" => "2008",
            "RDL-2010" => "2010",
            "RDL-2016" => "2016",
            ReportDocument.CrystalPositionedProfile => "2016",
            _ => throw Failure(definition, "RDL_EXPORT_PROFILE", definition.Profile,
                "The source profile has no qualified RDL translation.")
        };
        bool isNative = definition.Profile == ReportDocument.CrystalPositionedProfile;
        string target = "RDL-" + version;
        var writer = new RdlWriter(version, cancellationToken);
        writer._packageChildren = children;
        writer._packageChild = child;
        writer._packageManifest = packageManifest;
        if (isNative) {
            writer._diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_BINDING", OfficeDiagnosticSeverity.Warning,
                "Crystal data connections and saved records are omitted. Supply rows to the application-bound RDL dataset.",
                "Report", lossKind: OfficeConversionLossKind.Omission));
        } else {
            writer.RecordSourceBinding(definition.SourceMetadata);
        }
        if (definition.PrintDiagnostic is { } issue) {
            throw Failure(definition, issue.Code, issue.Location, issue.Message, issue, target, writer._diagnostics);
        }
        try {
            RejectPageHeaderSubreports(definition);
            XElement report = isNative ? writer.WritePositionedReport(definition) : writer.CreateReport(definition);
            if (!isNative && packageManifest is not null) {
                packageManifest.AddFirst(new XElement("Report", definition.Datasets.Select(dataset => ManifestDataset(dataset, null))));
            }
            if (children is not null && writer._packagedSitesWritten.Count != children.Count) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_SUBREPORT", "Report", "A linked invocation is outside the exported RDL sections.");
            }
            if (lossPolicy == OfficeLossPolicy.Fail &&
                writer._diagnostics.Any(diagnostic => diagnostic.LossKind is OfficeConversionLossKind.Omission or OfficeConversionLossKind.Unassessed)) {
                throw new OfficeConversionException("The selected RDL export policy blocks the reported conversion loss.",
                    new OfficeConversionReport(definition.Profile, target, null, 0, timer.Elapsed, writer._diagnostics));
            }
            byte[] bytes = Serialize(report, cancellationToken);
            return (bytes, new OfficeConversionReport(definition.Profile, target, null, definition.Sections.Count,
                timer.Elapsed, writer._diagnostics));
        } catch (ReportException ex) {
            throw Failure(definition, ex.Code, ex.Location, ex.Message, ex, target, writer._diagnostics);
        } catch (Exception ex) when (OfficeOutputLimit.Is(ex)) {
            throw Failure(definition, "RDL_EXPORT_LIMIT", "Report", "The authored RDL exceeds the output size limit.", ex,
                target, writer._diagnostics);
        } catch (Exception ex) when (ex is XmlException or ArgumentException) {
            throw Failure(definition, "RDL_EXPORT_XML", "Report", "The authored RDL contains invalid XML content.", ex,
                target, writer._diagnostics);
        }
    }

    private XElement CreateReport(ReportDocument definition) {
        var declarations = definition.SourceMetadata?.Declarations ?? Array.Empty<XElement>();
        if (definition.Sections.Count == 0 || (_version == "2008" && definition.Sections.Count != 1) ||
            (definition.Parameters.Count != 0 && !declarations.Any(element => element.Name.LocalName == "ReportParameters")) || definition.Datasets.Any(dataset => dataset.FieldTypes is not null || dataset.Execution is not null)) {
            throw new ReportException("RDL_EXPORT_DEFINITION", "Report", "The report contains definition behavior outside the RDL export profile.");
        }
        foreach (var dataset in definition.Datasets) RegisterName(dataset.Name, "Dataset");
        foreach (var section in definition.Sections) {
            foreach (var item in section.Items.Concat(section.PageBands?.Header ?? Array.Empty<ReportItem>())
                .Concat(section.PageBands?.Footer ?? Array.Empty<ReportItem>())) RegisterItemNames(item, depth: 0);
        }
        string source = _names.Add(RdlLocalBinding.SourceName) ? RdlLocalBinding.SourceName : AnonymousName("DataSource");
        var root = CreateRoot(definition);
        if (definition.Datasets.Count != 0) {
            root.AddFirst(new XElement(_ns + "DataSources", RdlLocalBinding.CreateSource(_ns, source)),
                new XElement(_ns + "DataSets", definition.Datasets.Select(dataset => WriteDataset(dataset, source))));
        }
        if (_version == "2008") root.Add(WriteSection(definition.Sections[0], "Report"));
        else root.Add(new XElement(_ns + "ReportSections", definition.Sections.Select((section, index) =>
            new XElement(_ns + "ReportSection", WriteSection(section, "Section " + (index + 1).ToString(CultureInfo.InvariantCulture))))));
        root.Add(declarations.Select(element => new XElement(element)));
        if (definition.Sections.Any(section => section.ConsumeContainerWhitespace)) {
            root.Add(new XElement(_ns + "ConsumeContainerWhitespace", true));
            // RDL stores the setting once for the report, so sections that kept their trailing whitespace lose it.
            if (definition.Sections.Any(section => !section.ConsumeContainerWhitespace)) {
                _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CONTAINER_WHITESPACE", OfficeDiagnosticSeverity.Warning,
                    "RDL applies ConsumeContainerWhitespace to every section, so sections that kept trailing whitespace can paginate differently.",
                    "Report", lossKind: OfficeConversionLossKind.Approximation));
            }
        }
        return root;
    }

    private XElement CreateRoot(ReportDocument definition) {
        var root = new XElement(_ns + "Report");
        if (definition.DefaultCulture.Name.Length != 0) root.Add(new XElement(_ns + "Language", definition.DefaultCulture.Name));
        if (definition.SourceMetadata is { } metadata) {
            if (metadata.Author is not null) root.Add(new XElement(_ns + "Author", metadata.Author));
            if (metadata.Description is not null) root.Add(new XElement(_ns + "Description", metadata.Description));
        }
        return root;
    }

    private void RecordSourceBinding(ReportSourceMetadata? metadata) {
        if (metadata is null) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_BINDING_UNASSESSED", OfficeDiagnosticSeverity.Warning,
                "The original data binding and expression mode metadata are unavailable. Review the saved definition and supply the datasets from the application.",
                "Report", lossKind: OfficeConversionLossKind.Unassessed));
        } else if (metadata.HasExternalDataBinding) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_EXTERNAL_BINDING", OfficeDiagnosticSeverity.Warning,
                "External data sources and stored queries are omitted. Supply the datasets from the application.",
                "Report", lossKind: OfficeConversionLossKind.Omission));
        }
    }

    private XElement WriteDataset(ReportDataset dataset, string source) {
        _token.ThrowIfCancellationRequested();
        if (dataset.Fields.Count == 0) {
            throw new ReportException("RDL_EXPORT_FIELDS", dataset.Name, "An exported RDL dataset requires at least one field.");
        }
        return new XElement(_ns + "DataSet", new XAttribute("Name", dataset.Name), RdlLocalBinding.CreateQuery(_ns, source),
            new XElement(_ns + "Fields", dataset.Fields.Select(field => {
                _token.ThrowIfCancellationRequested();
                CheckName(field.Key, dataset.Name);
                return new XElement(_ns + "Field", new XAttribute("Name", field.Key), new XElement(_ns + "DataField", field.Value));
            })));
    }

    private static byte[] Serialize(XElement report, CancellationToken token) {
        using var buffer = new OfficeBoundedContentStream(RdlReport.MaxXmlCharacters * 3);
        using (var xml = XmlWriter.Create(buffer, new XmlWriterSettings {
            Encoding = Utf8, Indent = true, NewLineChars = "\n", NewLineHandling = NewLineHandling.Entitize
        })) {
            report.Save(xml);
        }
        token.ThrowIfCancellationRequested();
        if (Utf8.GetCharCount(buffer.GetBuffer(), 0, (int)buffer.Length) > RdlReport.MaxXmlCharacters) {
            throw new ReportException("RDL_EXPORT_LIMIT", "Report", "The authored RDL exceeds the output character limit.");
        }
        buffer.Position = 0;
        using (var xml = XmlReader.Create(buffer, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = RdlReport.MaxXmlCharacters
        }))
        using (var bounded = new RdlXmlDepthReader(xml, token)) {
            while (bounded.Read()) { }
        }
        return buffer.ToArray();
    }

    private static OfficeConversionException Failure(ReportDocument definition, string code, string location, string message,
        Exception? cause = null, string target = "RDL", IEnumerable<OfficeDiagnostic>? findings = null) {
        var failure = new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Error, message, location, lossKind: OfficeConversionLossKind.Failure);
        return new OfficeConversionException(message, new OfficeConversionReport(definition.Profile, target, null, 0, TimeSpan.Zero,
            (findings ?? Array.Empty<OfficeDiagnostic>()).Append(failure)), cause);
    }

    private XElement Size(string element, double points, string location, bool positive = false) {
        if (!(points >= 0 && points <= MaxSizePoints)) {
            throw new ReportException("RDL_EXPORT_SIZE", location, "A length lies outside the RDL size range.");
        }
        double rounded = Math.Round(points, 9);
        if (positive && rounded <= 0) {
            throw new ReportException("RDL_EXPORT_SIZE", location, "A required positive length is below the RDL export precision.");
        }
        return new XElement(_ns + element, rounded.ToString("0.#########", CultureInfo.InvariantCulture) + "pt");
    }

    private void RegisterName(string name, string location) {
        CheckName(name, location);
        if (!_names.Add(name)) throw new ReportException("RDL_EXPORT_NAME", location, $"The RDL name '{name}' is repeated.");
    }

    private static void CheckName(string name, string location) {
        if (name.Length > 256 || !Identifier.IsMatch(name)) {
            throw new ReportException("RDL_EXPORT_NAME", location, $"'{name}' is outside the RDL identifier profile.");
        }
    }

    private string AnonymousName(string prefix) {
        string candidate;
        do {
            candidate = prefix + (++_anonymousCount).ToString(CultureInfo.InvariantCulture);
        } while (!_names.Add(candidate));
        return candidate;
    }
}
