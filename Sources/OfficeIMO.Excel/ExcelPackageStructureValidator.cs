using OfficeIMO.Excel.OpenXml;
using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>Checks the package and grid invariants OfficeIMO relies on to read and write a workbook.</summary>
    internal sealed partial class ExcelPackageStructureValidator {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int Relationships = OfficeXmlNamespaces.Relationships;
        private const string RelationshipPrefix = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
        private const string ChartRelationship = RelationshipPrefix + "chart";
        private const string QueryTableRelationship = RelationshipPrefix + "queryTable";
        private const string TableRelationship = RelationshipPrefix + "table";
        private const string CalculationChainRelationship = RelationshipPrefix + "calcChain";
        private const string ExtendedChartRelationship = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
        private readonly int _maximumErrors;
        private readonly CancellationToken _cancellationToken;
        private readonly Func<string, bool>? _supportsCompatibilityNamespace;
        private readonly bool _validateDocumentMarkup;
        private readonly bool _reportIncompleteCoverage;
        private readonly List<ExcelPackageStructureIssue> _issues = new();

        private ExcelPackageStructureValidator(int maximumErrors, CancellationToken cancellationToken,
            OfficeOpenXmlFileFormatVersion? version, bool reportIncompleteCoverage) {
            _maximumErrors = maximumErrors;
            _cancellationToken = cancellationToken;
            _validateDocumentMarkup = version.HasValue;
            _reportIncompleteCoverage = reportIncompleteCoverage;
            if (version is { } target)
                _supportsCompatibilityNamespace = uri =>
                    ExcelStylesheet.IsUnderstoodSpreadsheetNamespace(uri, target)
                    || ExcelMarkupCompatibility.GetExtensionVersion(uri) is { } introduced && target >= introduced;
        }

        private bool Full => _issues.Count >= _maximumErrors;

        internal static IReadOnlyList<ExcelPackageStructureIssue> Validate(Stream source,
            int maximumErrors = int.MaxValue, CancellationToken cancellationToken = default,
            OfficeOpenXmlFileFormatVersion? version = null, bool reportIncompleteCoverage = false) {
            var validator = new ExcelPackageStructureValidator(maximumErrors, cancellationToken, version, reportIncompleteCoverage);
            cancellationToken.ThrowIfCancellationRequested();
            try {
                using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
                validator.Validate(package);
            } catch (Exception exception) when (exception is InvalidDataException or XmlException) {
                validator.Report("package", null, null, exception.Message);
            }
            cancellationToken.ThrowIfCancellationRequested();
            return validator._issues;
        }

        private void Validate(OfficeOpcPackage package) {
            OfficeOpcRelationship[] workbookLinks = package.GetRelationships(null)
                .Where(relationship => relationship.Type == OfficeOpcPackage.OfficeDocumentRelationshipType).ToArray();
            if (workbookLinks.Length != 1 || workbookLinks[0].TargetPartName is not string workbookName || !package.PartExists(workbookName)) {
                Report("workbook-part", null, null, "The package must have one internal workbook relationship that targets an existing part.");
                return;
            }

            using OfficePooledBytes workbookBytes = package.ReadPart(workbookName);
            OfficeXmlNode workbook = ReadRoot(package, workbookBytes);
            if (!workbook.Is(Spreadsheet, "workbook")) {
                Report("workbook-root", workbookName, null, "The workbook part has no SpreadsheetML workbook root.");
                return;
            }

            string? stylesName = package.GetRelatedPartName(workbookName, RelationshipPrefix + "styles");
            int styleCount = 0;
            if (stylesName != null && package.PartExists(stylesName)) {
                using OfficePooledBytes stylesBytes = package.ReadPart(stylesName);
                styleCount = ValidateStyles(ReadRoot(package, stylesBytes), stylesName);
            }
            string? stringsName = package.GetRelatedPartName(workbookName, RelationshipPrefix + "sharedStrings");
            int? sharedStringCount = stringsName == null || !package.PartExists(stringsName)
                ? null
                : CountSharedStrings(package, stringsName);

            var sheetIds = new HashSet<uint>();
            var sheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var sheetTargets = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            foreach (OfficeXmlNode sheet in workbook.Child(Spreadsheet, "sheets").Children(Spreadsheet, "sheet")) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (Full) return;
                string? name = sheet.Attribute("name");
                string path = name == null ? "/workbook/sheets/sheet" : "/workbook/sheets/sheet [" + name + "]";
                if (string.IsNullOrEmpty(name) || !sheetNames.Add(name!)) {
                    Report("sheet-name", workbookName, path, "The sheet name is missing, empty, or duplicated.");
                }
                if (!TryReadUnsigned(sheet.Attribute("sheetId"), out uint sheetId) || sheetId == 0 || !sheetIds.Add(sheetId)) {
                    Report("sheet-id", workbookName, path, "The sheet id is missing, invalid, or duplicated.");
                }

                string? id = sheet.Attribute(Relationships, "id");
                OfficeOpcRelationship? relationship = id == null ? null : package.FindRelationship(workbookName, id);
                if (relationship?.TargetPartName is not string target || !package.PartExists(target) || !sheetTargets.Add(target)) {
                    Report("sheet-relationship", workbookName, path, "The sheet must reference its own existing part.");
                    continue;
                }

                string? expectedRoot = relationship.Type switch {
                    RelationshipPrefix + "worksheet" => "worksheet",
                    RelationshipPrefix + "chartsheet" => "chartsheet",
                    RelationshipPrefix + "dialogsheet" => "dialogsheet",
                    "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" or
                    "http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet" => "macrosheet",
                    _ => null
                };
                if (expectedRoot == null) {
                    Report("sheet-relationship-type", workbookName, path, "The sheet relationship must identify a sheet part.");
                    continue;
                }

                using OfficePooledBytes sheetBytes = package.ReadPart(target);
                OfficeXmlNode sheetRoot = ReadRoot(package, sheetBytes);
                if (expectedRoot == "worksheet") {
                    ValidateWorksheet(sheetRoot, target, styleCount, sharedStringCount);
                } else if (!sheetRoot.Is(Spreadsheet, expectedRoot)
                    && !(expectedRoot == "macrosheet" && sheetRoot.Is("http://schemas.microsoft.com/office/excel/2006/main", "macrosheet"))) {
                    Report("sheet-root", target, null, $"The sheet part has no {expectedRoot} root.");
                }
            }

            ValidateRelationships(package, styleCount);
        }

        private void ValidateRelationships(OfficeOpcPackage package, int styleCount) {
            var parts = new Queue<string?>();
            var seen = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            var charts = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            var queryTables = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            var tables = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            var unassessedParts = _reportIncompleteCoverage
                ? new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance) : null;
            parts.Enqueue(null);
            while (!Full && parts.Count > 0) {
                _cancellationToken.ThrowIfCancellationRequested();
                string? owner = parts.Dequeue();
                foreach (OfficeOpcRelationship relationship in package.GetRelationships(owner)) {
                    if (relationship.IsExternal || (relationship.Type == RelationshipPrefix + "hyperlink"
                        && relationship.Target.StartsWith("#", StringComparison.Ordinal))) continue;
                    if (relationship.TargetPartName is not string target || !package.PartExists(target)) {
                        Report("relationship-target", owner, null, $"Relationship '{relationship.Id}' has no existing internal target.");
                    } else {
                        if (seen.Add(target)) {
                            if (package.GetContentType(target) == null)
                                Report("content-type", target, null, "The package declares no content type for this part.");
                            parts.Enqueue(target);
                        }

                        // A part can be reached through a hyperlink before its typed relationship is read.
                        if (!Full && _validateDocumentMarkup && (relationship.Type switch {
                            ChartRelationship => charts.Add(target),
                            QueryTableRelationship => queryTables.Add(target),
                            TableRelationship => tables.Add(target),
                            CalculationChainRelationship or ExtendedChartRelationship => unassessedParts?.Add(target) == true,
                            _ => false
                        }) && package.GetContentType(target) != null)
                            ValidateRelatedMarkup(package, relationship.Type, target, styleCount);
                    }
                    if (Full) return;
                }
            }
        }

        private void ValidateRelatedMarkup(OfficeOpcPackage package, string relationshipType, string partName, int styleCount) {
            switch (relationshipType) {
                case CalculationChainRelationship:
                    ValidateCalculationChainCoverage(package, partName, styleCount);
                    break;
                case ExtendedChartRelationship:
                    ReportIncompleteCoverage(partName, "the extended chart");
                    break;
                case ChartRelationship:
                    using (OfficePooledBytes bytes = package.ReadPart(partName)) {
                        const int chartNamespace = OfficeXmlNamespaces.Chart;
                        OfficeXmlNode root = ReadRoot(package, bytes);
                        if (!root.Is(chartNamespace, "chartSpace")) {
                            Report("chart-root", partName, null, "The chart part has no DrawingML chartSpace root.");
                            break;
                        }
                        OfficeXmlNode chart = root.Child(chartNamespace, "chart");
                        if (!chart.Exists || chart.NextSiblingNamed(chartNamespace, "chart").Exists)
                            Report("chart-content", partName, "/chartSpace", "The chart part must contain one chart element.");
                        else {
                            OfficeXmlNode plotArea = chart.Child(chartNamespace, "plotArea");
                            if (!plotArea.Exists || plotArea.NextSiblingNamed(chartNamespace, "plotArea").Exists)
                                Report("chart-content", partName, "/chartSpace/chart", "The chart must contain one plotArea element.");
                        }
                        if (_reportIncompleteCoverage)
                            ValidateChartExtensionCoverage(root, partName);
                    }
                    break;
                case TableRelationship:
                    using (OfficePooledBytes bytes = package.ReadPart(partName))
                        ValidateTable(ReadRoot(package, bytes), partName);
                    break;
                case QueryTableRelationship:
                    using (OfficePooledBytes bytes = package.ReadPart(partName)) {
                        OfficeXmlNode root = ReadRoot(package, bytes);
                        if (!root.Is(Spreadsheet, "queryTable")) {
                            Report("query-table-root", partName, null, "The query-table part has no SpreadsheetML queryTable root.");
                            break;
                        }
                        if (root.Attribute("name") == null)
                            Report("query-table-name", partName, "/queryTable", "The query table is missing its 'name' attribute.");
                        if (!TryReadUnsigned(root.Attribute("connectionId"), out _))
                            Report("query-table-connection", partName, "/queryTable", "The query table has a missing or invalid 'connectionId' attribute.");
                    }
                    break;
            }
        }

        private void ValidateCalculationChainCoverage(OfficeOpcPackage package, string partName, int styleCount) {
            OfficeXmlPullReader reader = package.OpenXml(partName, out OfficePooledBytes bytes,
                supportsCompatibilityNamespace: _supportsCompatibilityNamespace);
            using (bytes) {
                while (reader.Read()) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != 2
                        || !reader.IsElement(Spreadsheet, "c")
                        || !reader.TryGetAttribute(OfficeXmlNamespaces.None, "s", out string flag)) continue;
                    if (OfficeXmlViewValues.ParseBoolean(flag) == null) {
                        Report("calc-chain-child-flag", partName, "/calcChain/c",
                            "The calculation-chain attribute 's' must be a Boolean.");
                        continue;
                    }

                    // The prior validator also interpreted numeric s as a cell format index.
                    // Preserve its non-passing verdict without describing a child-chain flag as an invalid style reference.
                    if (!TryReadUnsigned(flag, out uint index) || index < styleCount) continue;
                    ReportIncompleteCoverage(partName, "the legacy calculation-chain index compatibility check");
                    return;
                }
            }
        }

        private void ValidateChartExtensionCoverage(OfficeXmlNode chart, string partName) {
            const string chart2010 = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
            const string chart2014 = "http://schemas.microsoft.com/office/drawing/2014/chart";
            foreach (OfficeXmlNode extension in chart.Descendants(OfficeXmlNamespaces.Chart, "ext")) {
                _cancellationToken.ThrowIfCancellationRequested();
                OfficeXmlNode payload = extension.FirstChild;
                bool hasText = !string.IsNullOrWhiteSpace(extension.InnerText);
                if (!hasText && string.Equals(extension.Attribute("uri"), ExcelExtensionUris.ChartUniqueId, StringComparison.OrdinalIgnoreCase)
                    && payload.Is(chart2014, "uniqueId") && payload.NextSibling.IsNone
                    && payload.FirstChild.IsNone && Guid.TryParseExact(payload.Attribute("val"), "B", out _)) continue;
                if (!hasText && string.Equals(extension.Attribute("uri"), ExcelExtensionUris.PivotChartOptions, StringComparison.OrdinalIgnoreCase)
                    && payload.Is(chart2010, "pivotOptions") && payload.NextSibling.IsNone && IsKnownPivotChartOptions(payload)) continue;
                ReportIncompleteCoverage(partName, "chart extensions");
                return;
            }
        }

        // The field buttons of a pivot chart: each at most once, in schema order, with a Boolean value.
        private static bool IsKnownPivotChartOptions(OfficeXmlNode options) {
            string[] buttons = { "dropZoneFilter", "dropZoneCategories", "dropZoneData", "dropZoneSeries", "dropZonesVisible" };
            int next = 0;
            if (options.Attributes().Count > 0) return false;
            foreach (OfficeXmlNode button in options.Children()) {
                int index = Array.IndexOf(buttons, button.LocalName, next);
                if (index < 0 || button.FirstChild.Exists || button.Attributes().Any(attribute => attribute.LocalName != "val" || attribute.NamespaceUri.Length > 0) || !button.Is(options.NamespaceUri, button.LocalName)
                    || button.Attribute("val") is not (null or "0" or "1" or "true" or "false")) return false;
                next = index + 1;
            }
            return true;
        }

        // OfficeXmlTree lazily reads names, attributes and text from the caller's rented part buffer.
        private OfficeXmlNode ReadRoot(OfficeOpcPackage package, OfficePooledBytes bytes) {
            OfficeXmlTree tree = OfficeXmlTree.Parse(bytes.Array, bytes.Length, package.Namespaces,
                processMarkupCompatibility: true, supportsCompatibilityNamespace: _supportsCompatibilityNamespace);
            return new OfficeXmlNode(tree, tree.Root);
        }

        private int CountSharedStrings(OfficeOpcPackage package, string partName) {
            OfficeXmlPullReader reader = package.OpenXml(partName, out OfficePooledBytes bytes,
                supportsCompatibilityNamespace: _supportsCompatibilityNamespace);
            using (bytes) {
                int count = 0;
                while (reader.Read()) {
                    if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                    if (reader.Depth == 1 && (reader.NamespaceId != Spreadsheet || !reader.LocalNameEquals("sst"))) {
                        Report("shared-strings-root", partName, null, "The shared string part has no SpreadsheetML sst root.");
                        return 0;
                    }
                    if (reader.Depth != 2 || reader.NamespaceId != Spreadsheet || !reader.LocalNameEquals("si")) continue;
                    _cancellationToken.ThrowIfCancellationRequested();
                    count++;
                }
                return count;
            }
        }

        private int ValidateStyles(OfficeXmlNode root, string partName) {
            if (!root.Is(Spreadsheet, "styleSheet")) {
                Report("styles-root", partName, null, "The styles part has no SpreadsheetML styleSheet root.");
                return 0;
            }

            if (_validateDocumentMarkup) ValidateFontChildren(root, partName);

            int count = 0;
            foreach (OfficeXmlNode format in root.Child(Spreadsheet, "cellXfs").Children(Spreadsheet, "xf")) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (Full) return count;
                count++;
                foreach (OfficeXmlNode child in format.Children()) {
                    if (child.NamespaceId != Spreadsheet || child.LocalName is "alignment" or "protection" or "extLst") continue;
                    Report("cell-format-child", partName, "/styleSheet/cellXfs/xf[" + count.ToString(CultureInfo.InvariantCulture) + "]",
                        "Unexpected cell format child '" + child.LocalName + "'.");
                }
            }
            return count;
        }

        private void ReportIncompleteCoverage(string partName, string scope) =>
            Report(ExcelDocument.IncompleteSchemaCoverageId, partName, null,
                $"Excel schema validation is incomplete for {scope}.");

        private void Report(string code, string? partName, string? path, string message) {
            if (!Full) _issues.Add(new ExcelPackageStructureIssue(code, partName, path, message));
        }

        private static bool TryReadUnsigned(string? text, out uint value) =>
            uint.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
    }

    internal sealed record ExcelPackageStructureIssue(string Code, string? PartName, string? Path, string Message);
}
