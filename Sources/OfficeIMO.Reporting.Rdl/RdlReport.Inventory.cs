using System.Text;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

public static partial class RdlReport {
    /// <summary>Gets the RDL and RDLC format for <see cref="ReportInventory"/>.</summary>
    public static ReportFormat Format { get; } = CreateFormat(new RdlReportLoadOptions());

    /// <summary>Creates the RDL and RDLC format for <see cref="ReportInventory"/> with load settings, such as a smaller size limit.</summary>
    /// <param name="options">The load settings. They are copied now.</param>
    public static ReportFormat CreateFormat(RdlReportLoadOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        options.Validate();
        long maxCharacters = options.MaxXmlCharacters, maxBytes = options.ReadLimit;
        return new ReportFormat("RDL", [".rdl", ".rdlc"], (source, token) => {
            byte[] bytes = OfficeStreamReader.ReadRemainingBytes(source, token, maxBytes);
            using var buffer = new MemoryStream(bytes, writable: false);
            return InspectDefinition(buffer, maxCharacters, token);
        });
    }

    /// <summary>The inventory format for RDL definitions stored in the internal exchange format.</summary>
    internal static ReportFormat ExchangeFormat { get; } = new("RDL exchange", [".report.json"], InspectExchange);

    private static ReportInventoryInspection InspectDefinition(Stream source, long maxCharacters, CancellationToken token) {
        var document = ReadDocument(source, token, maxCharacters);
        var reader = new RdlReader(document, token);
        var root = document.Root!;
        var features = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var element in root.Descendants()) {
            token.ThrowIfCancellationRequested();
            if (element.Name.Namespace != root.Name.Namespace) continue;
            string? feature = element.Name.LocalName switch {
                "DataSet" or "ReportParameter" or "ReportSection" or "Tablix" or "Textbox" or "Line" or "Rectangle"
                    or "PageHeader" or "PageFooter" or "Image" or "Chart" or "Subreport" => element.Name.LocalName,
                _ => null
            };
            if (feature is null) continue;
            features.TryGetValue(feature, out int count);
            features[feature] = count + 1;
        }

        XNamespace ns = root.Name.Namespace;
        var datasets = root.Elements(ns + "DataSets").Elements(ns + "DataSet")
            .Select(element => (string?)element.Attribute("Name")).OfType<string>().ToArray();
        var parameters = root.Elements(ns + "ReportParameters").Elements(ns + "ReportParameter")
            .Select(element => new {
                Name = (string?)element.Attribute("Name"),
                Type = (string?)element.Element(ns + "DataType")
            }).Where(parameter => !string.IsNullOrEmpty(parameter.Name))
            .Select(parameter => new ReportInventoryParameter(parameter.Name!, parameter.Type switch {
                "Boolean" => typeof(bool),
                "DateTime" => typeof(DateTime),
                "Float" => typeof(double),
                "Integer" => typeof(int),
                "String" => typeof(string),
                _ => null
            })).ToArray();
        bool? external = null;
        try {
            external = reader.HasExternalDataBinding();
        } catch (ReportException) {
            // Ambiguous declarations will be diagnosed by the normal definition reader.
        }

        ReportInventoryInspection inspected;
        try {
            inspected = DescribeDefinition(reader.Read(), features, token);
        } catch (ReportException exception) {
            inspected = new ReportInventoryInspection(reader.Profile, Features: features,
                Finding: new ReportInventoryFinding(exception.Code, ReportInventoryStatus.Blocked));
        }
        return inspected with { HasExternalDataBinding = external, DeclaredDatasets = datasets, DeclaredParameters = parameters };
    }

    private static ReportInventoryInspection InspectExchange(Stream source, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        using var reader = new StreamReader(source, new UTF8Encoding(false, true), false, 4096, leaveOpen: true);
        string document;
        try {
            document = reader.ReadToEnd();
        } catch (DecoderFallbackException) {
            return new ReportInventoryInspection(Finding: new ReportInventoryFinding("REPORT_INVENTORY_INVALID_ENCODING", ReportInventoryStatus.Blocked));
        }
        token.ThrowIfCancellationRequested();
        var definition = ReadExchange(document);
        var features = new Dictionary<string, int>(StringComparer.Ordinal) {
            ["DataSet"] = definition.DatasetNames.Count,
            ["ReportSection"] = definition.Sections.Count,
            ["Tablix"] = 0, ["Textbox"] = 0
        };
        foreach (var section in definition.Sections) CountItems(section.Items);
        return DescribeDefinition(definition, features, token);

        void CountItems(IEnumerable<ReportItem> items) {
            foreach (var item in items) {
                token.ThrowIfCancellationRequested();
                if (item is ReportTextItem) features["Textbox"]++;
                if (item is not ReportTableItem table) continue;
                features["Tablix"]++;
                foreach (var row in table.Rows) CountItems(row.Cells);
            }
        }
    }

    private static ReportInventoryInspection DescribeDefinition(ReportDocument definition,
        IReadOnlyDictionary<string, int> features, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (definition.PrintDiagnostic is not null) return new ReportInventoryInspection(Definition: definition, Features: features);

        string? normalized = null;
        try {
            normalized = WriteExchange(definition);
        } catch (ReportException) {
            // A compiled definition can exceed the candidate exchange schema's narrower fingerprint profile.
        }
        token.ThrowIfCancellationRequested();
        return new ReportInventoryInspection(Definition: definition, Features: features,
            Fingerprint: normalized is null ? null : ReportInventory.Hash(Encoding.UTF8.GetBytes(normalized)),
            FingerprintMethod: normalized is null ? null : "rdl-exchange-definition-v0-sha256");
    }
}
