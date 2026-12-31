using System.Data;
using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A diagnostic issue discovered in an Excel workbook.
    /// </summary>
    public sealed class ExcelWorkbookDiagnosticIssue {
        internal ExcelWorkbookDiagnosticIssue(string category, OfficeDiagnosticSeverity severity, string message, string? sheetName = null, string? address = null, string? repairAction = null) {
            Category = category;
            Severity = severity;
            Message = message;
            SheetName = sheetName;
            Address = address;
            RepairAction = repairAction;
        }

        /// <summary>Gets the diagnostic category.</summary>
        public string Category { get; }
        /// <summary>Gets the finding severity.</summary>
        public OfficeDiagnosticSeverity Severity { get; }
        /// <summary>Gets the human-readable explanation.</summary>
        public string Message { get; }
        /// <summary>Gets the affected worksheet name, when applicable.</summary>
        public string? SheetName { get; }
        /// <summary>Gets the affected cell or range address, when applicable.</summary>
        public string? Address { get; }
        /// <summary>Gets a suggested repair action, when one is available.</summary>
        public string? RepairAction { get; }
    }

    /// <summary>
    /// Diagnostic report produced by the workbook doctor.
    /// </summary>
    public sealed class ExcelWorkbookDiagnosticReport {
        internal ExcelWorkbookDiagnosticReport(IReadOnlyList<ExcelWorkbookDiagnosticIssue> issues, int repairedIssueCount) {
            Issues = issues;
            RepairedIssueCount = repairedIssueCount;
        }

        /// <summary>Gets issues discovered by the scan.</summary>
        public IReadOnlyList<ExcelWorkbookDiagnosticIssue> Issues { get; }
        /// <summary>Gets the number of issues repaired before the diagnostic scan.</summary>
        public int RepairedIssueCount { get; }
        /// <summary>Gets whether the report contains an error.</summary>
        public bool HasErrors => Issues.Any(issue => issue.Severity == OfficeDiagnosticSeverity.Error);
        /// <summary>Gets whether the report contains a warning.</summary>
        public bool HasWarnings => Issues.Any(issue => issue.Severity == OfficeDiagnosticSeverity.Warning);
    }

    /// <summary>
    /// Options for workbook diagnostic scans and safe repairs.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelWorkbookDoctorOptions {
        /// <summary>Gets or sets whether to check workbook package and worksheet structure.</summary>
        /// <remarks>Use <see cref="ExcelDocument.ValidateDocument"/> for structural validation with version-aware markup compatibility.</remarks>
        public bool CheckStructure { get; set; } = true;
        /// <summary>Gets or sets whether to check duplicate and broken defined names.</summary>
        public bool CheckDefinedNames { get; set; } = true;
        /// <summary>Gets or sets whether to check external and volatile formulas.</summary>
        public bool CheckFormulas { get; set; } = true;
        /// <summary>Gets or sets whether to check table naming.</summary>
        public bool CheckTables { get; set; } = true;
        /// <summary>Gets or sets whether to check embedded drawing content.</summary>
        public bool CheckDrawings { get; set; } = true;
        /// <summary>Gets or sets whether to inspect data-model and external-query parts.</summary>
        public bool CheckConnections { get; set; } = true;
        /// <summary>Gets or sets whether invalid defined names are removed before scanning.</summary>
        public bool RepairDefinedNames { get; set; }
    }

    /// <summary>
    /// Named range metadata with scope and hidden state.
    /// </summary>
    public sealed class ExcelNamedRangeInfo {
        internal ExcelNamedRangeInfo(string name, string reference, string? sheetName, bool hidden, bool builtIn) {
            Name = name;
            Reference = reference;
            SheetName = sheetName;
            Hidden = hidden;
            IsBuiltIn = builtIn;
        }

        /// <summary>Gets the defined name.</summary>
        public string Name { get; }
        /// <summary>Gets the formula or range reference assigned to the name.</summary>
        public string Reference { get; }
        /// <summary>Gets the worksheet scope, or <see langword="null"/> for workbook scope.</summary>
        public string? SheetName { get; }
        /// <summary>Gets whether Excel hides the name from normal user interfaces.</summary>
        public bool Hidden { get; }
        /// <summary>Gets whether the name is an Excel built-in such as <c>_xlnm.Print_Area</c>.</summary>
        public bool IsBuiltIn { get; }
    }

    /// <summary>
    /// One workbook difference discovered by a structural/value comparison.
    /// </summary>
    public sealed class ExcelWorkbookDifference {
        internal ExcelWorkbookDifference(string category, string message, string? sheetName = null, string? address = null, string? leftValue = null, string? rightValue = null) {
            Category = category;
            Message = message;
            SheetName = sheetName;
            Address = address;
            LeftValue = leftValue;
            RightValue = rightValue;
        }

        /// <summary>Gets the difference category.</summary>
        public string Category { get; }
        /// <summary>Gets the human-readable difference description.</summary>
        public string Message { get; }
        /// <summary>Gets the affected worksheet name, when applicable.</summary>
        public string? SheetName { get; }
        /// <summary>Gets the affected cell or range address, when applicable.</summary>
        public string? Address { get; }
        /// <summary>Gets the formula or visible value from the left workbook.</summary>
        public string? LeftValue { get; }
        /// <summary>Gets the formula or visible value from the right workbook.</summary>
        public string? RightValue { get; }
    }

    /// <summary>
    /// Workbook comparison report.
    /// </summary>
    public sealed class ExcelWorkbookDiffReport {
        internal ExcelWorkbookDiffReport(IReadOnlyList<ExcelWorkbookDifference> differences) {
            Differences = differences;
        }

        /// <summary>Gets structural and cell differences up to the requested limit.</summary>
        public IReadOnlyList<ExcelWorkbookDifference> Differences { get; }
        /// <summary>Gets whether the comparison recorded no differences.</summary>
        /// <remarks>With a positive difference limit, this represents equality only across the compared sheet presence, used ranges, formulas, and visible cell text.</remarks>
        public bool AreEqual => Differences.Count == 0;
    }

    /// <summary>
    /// Explicit large-workbook streaming capability contract for the current workbook.
    /// </summary>
    public sealed class ExcelStreamingContractReport {
        internal ExcelStreamingContractReport(int worksheetCount, int estimatedCellCount, bool hasDirectDataSetFastSaveState, bool hasDeferredDirectDataSetImport, string recommendation) {
            WorksheetCount = worksheetCount;
            EstimatedCellCount = estimatedCellCount;
            HasDirectDataSetFastSaveState = hasDirectDataSetFastSaveState;
            HasDeferredDirectDataSetImport = hasDeferredDirectDataSetImport;
            Recommendation = recommendation;
        }

        /// <summary>Gets the workbook's worksheet count.</summary>
        public int WorksheetCount { get; }
        /// <summary>Gets the number of materialized cells observed in the inspection snapshot.</summary>
        public int EstimatedCellCount { get; }
        /// <summary>Gets whether direct DataSet fast-save state is active.</summary>
        public bool HasDirectDataSetFastSaveState { get; }
        /// <summary>Gets whether a direct DataSet import is deferred until save.</summary>
        public bool HasDeferredDirectDataSetImport { get; }
        /// <summary>Gets workflow guidance based on workbook size and current direct-write state.</summary>
        public string Recommendation { get; }
    }

    /// <summary>
    /// Data-model and external-query awareness report.
    /// </summary>
    public sealed class ExcelDataModelReport {
        internal ExcelDataModelReport(int connectionPartCount, int queryTablePartCount, int modelPartCount, int externalLinkPartCount, IReadOnlyList<string> details) {
            ConnectionPartCount = connectionPartCount;
            QueryTablePartCount = queryTablePartCount;
            ModelPartCount = modelPartCount;
            ExternalLinkPartCount = externalLinkPartCount;
            Details = details;
        }

        /// <summary>Gets the number of workbook connection parts.</summary>
        public int ConnectionPartCount { get; }
        /// <summary>Gets the number of query-table parts.</summary>
        public int QueryTablePartCount { get; }
        /// <summary>Gets the number of data-model parts.</summary>
        public int ModelPartCount { get; }
        /// <summary>Gets the number of external-link parts.</summary>
        public int ExternalLinkPartCount { get; }
        /// <summary>Gets distinct package-part URIs associated with discovered data sources.</summary>
        public IReadOnlyList<string> Details { get; }
        /// <summary>Gets whether the workbook contains connections, queries, a data model, or external links.</summary>
        public bool HasDataModelOrQueries => ConnectionPartCount > 0 || QueryTablePartCount > 0 || ModelPartCount > 0 || ExternalLinkPartCount > 0;
    }

    public partial class ExcelDocument {
        // Kept in a nested class so the set initializes on its own, apart from the workbook's shared static state.
        internal static class WorkbookIntelligenceFunctions {
            internal static readonly HashSet<string> Volatile = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
                "NOW", "TODAY", "RAND", "RANDARRAY", "RANDBETWEEN", "OFFSET", "INDIRECT", "INFO", "CELL"
            };

            /// <summary>
            /// Whether formula text calls a volatile function outside its strings and quoted sheet names. A scan without
            /// parsing, as a calculation asks this for every formula.
            /// </summary>
            internal static bool CallsVolatile(string formula) {
                char quote = '\0';
                int nameStart = 0;
                for (int index = 0; index < formula.Length; index++) {
                    char character = formula[index];
                    if (quote != '\0') {
                        if (character == quote) quote = '\0';
                        nameStart = index + 1;
                    } else if (character is '"' or '\'') {
                        quote = character;
                        nameStart = index + 1;
                    } else if (character == '(') {
                        // The longest name is RANDBETWEEN; a new function carries a prefix in the file.
                        if (index - nameStart is >= 3 and <= 24) {
                            string name = formula.Substring(nameStart, index - nameStart);
                            if (name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase)) name = name.Substring(6);
                            if (Volatile.Contains(name)) return true;
                        }
                        nameStart = index + 1;
                    } else if (!char.IsLetterOrDigit(character) && character is not ('_' or '.')) {
                        nameStart = index + 1;
                    }
                }
                return false;
            }
        }

        /// <summary>
        /// Runs workbook diagnostics and optional safe repairs for common automation hazards.
        /// </summary>
        public ExcelWorkbookDiagnosticReport RunWorkbookDoctor(ExcelWorkbookDoctorOptions? options = null) {
            options ??= new ExcelWorkbookDoctorOptions();
            int repaired = 0;
            if (options.RepairDefinedNames) {
                const int ns = OfficeXmlNamespaces.SpreadsheetML;
                int CountDefinedNames() => ExcelPartRef.Workbook(this).Root.Child(ns, "definedNames").Children(ns, "definedName").Count;
                int before = CountDefinedNames();
                RepairDefinedNames(save: true);
                int after = CountDefinedNames();
                repaired += Math.Max(0, before - after);
            }

            var issues = new List<ExcelWorkbookDiagnosticIssue>();
            if (options.CheckStructure) {
                foreach (ExcelPackageStructureIssue issue in ValidateCurrentStructure(maximumErrors: 50)) {
                    issues.Add(new ExcelWorkbookDiagnosticIssue("Structure", OfficeDiagnosticSeverity.Error, issue.Message,
                        repairAction: "Inspect package XML or save with validation enabled."));
                }
            }

            if (options.CheckDefinedNames) AddDefinedNameDiagnostics(issues);
            if (options.CheckFormulas) AddFormulaDiagnostics(issues);
            if (options.CheckTables) AddTableDiagnostics(issues);
            if (options.CheckDrawings) AddDrawingDiagnostics(issues);
            if (options.CheckConnections) AddConnectionDiagnostics(issues);

            return new ExcelWorkbookDiagnosticReport(issues, repaired);
        }

        /// <summary>
        /// Returns defined names with their scope, hidden and built-in state.
        /// </summary>
        /// <param name="scope">Sheet whose local names to return; <see langword="null"/> returns every workbook and sheet-scoped name.</param>
        /// <param name="includeBuiltIn">Whether to include Excel built-in names such as <c>_xlnm.Print_Area</c>.</param>
        /// <param name="includeHidden">Whether to include names hidden from Excel's name manager.</param>
        /// <returns>Names in workbook order. External workbook references show the linked workbook name.</returns>
        public IReadOnlyList<ExcelNamedRangeInfo> GetNamedRanges(ExcelSheet? scope = null, bool includeBuiltIn = true, bool includeHidden = true) {
            IReadOnlyList<ExcelNamedRangeInfo> names = ReadNamedRanges(includeBuiltIn, includeHidden);
            var result = new List<ExcelNamedRangeInfo>(names.Count);
            foreach (ExcelNamedRangeInfo name in names) {
                if (scope != null && !string.Equals(name.SheetName, scope.Name, StringComparison.OrdinalIgnoreCase)) continue;
                result.Add(name.Reference.IndexOf('[') >= 0
                    ? new ExcelNamedRangeInfo(name.Name, ShowExternalWorkbookReferences(name.Reference), name.SheetName, name.Hidden, name.IsBuiltIn)
                    : name);
            }
            return result.AsReadOnly();
        }

        internal IReadOnlyList<ExcelNamedRangeInfo> ReadNamedRanges(bool includeBuiltIn = true, bool includeHidden = true) =>
            ExecuteReadWithoutMaterializing(() => {
                if (TryReadWorkbookObjectPackage((includeBuiltIn, includeHidden), static (package, filter) => {
                    string part = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)
                        ?? throw new InvalidOperationException("Workbook part is missing.");
                    using OfficePooledBytes markup = package.ReadPart(part);
                    OfficeXmlTree tree = OfficeXmlTree.Parse(markup.Array, markup.Length, package.Namespaces);
                    return ReadNamedRangeReport(new OfficeXmlNode(tree, tree.Root), filter.includeBuiltIn, filter.includeHidden);
                }, out IReadOnlyList<ExcelNamedRangeInfo> owned)) return owned;

                return ReadNamedRangeReport(ExcelPartRef.Workbook(this).Root, includeBuiltIn, includeHidden);
            });

        private static IReadOnlyList<ExcelNamedRangeInfo> ReadNamedRangeReport(OfficeXmlNode workbook, bool includeBuiltIn, bool includeHidden) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode names = workbook.Child(spreadsheet, "definedNames");
            if (names.IsNone) return Array.Empty<ExcelNamedRangeInfo>();

            var sheets = workbook.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet").ToList();
            var result = new List<ExcelNamedRangeInfo>();
            foreach (OfficeXmlNode name in names.Children(spreadsheet, "definedName")) {
                string value = name.Attribute("name") ?? string.Empty;
                bool builtIn = value.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase);
                bool hidden = name.BooleanAttribute("hidden") ?? false;
                if ((!includeBuiltIn && builtIn) || (!includeHidden && hidden)) continue;

                string? sheetName = name.UInt32Attribute("localSheetId") is uint local && local < sheets.Count
                    ? sheets[(int)local].Attribute("name") : null;
                result.Add(new ExcelNamedRangeInfo(value, name.InnerText, sheetName, hidden, builtIn));
            }
            return result;
        }

        /// <summary>
        /// Renames an existing workbook or sheet-scoped defined name.
        /// </summary>
        public bool RenameNamedRange(string oldName, string newName, ExcelSheet? scope = null, ExcelDefinedNameValidationMode validationMode = ExcelDefinedNameValidationMode.Sanitize, bool save = true) {
            ArgumentException.ThrowIfNullOrWhiteSpace(oldName);
            ArgumentException.ThrowIfNullOrWhiteSpace(newName);

            string? reference = GetNamedRangeText(oldName, scope);
            if (reference == null) return false;

            bool hidden = ReadNamedRanges(includeBuiltIn: true, includeHidden: true)
                .FirstOrDefault(item => string.Equals(item.Name, oldName, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(item.SheetName, scope?.Name, StringComparison.OrdinalIgnoreCase))?.Hidden ?? false;

            string validatedName = NormalizeDefinedName(newName, validationMode);
            string validatedReference = NormalizeRange(reference, scope, validationMode);

            RemoveNamedRange(oldName, scope, save: false);
            SetNamedRange(validatedName, validatedReference, scope, save: save, hidden: hidden, validationMode: validationMode);
            return true;
        }

        /// <summary>
        /// Compares this workbook with another workbook by sheets, dimensions, formulas, and visible cell text.
        /// </summary>
        /// <param name="other">Workbook to compare with this workbook.</param>
        /// <param name="maxDifferences">Maximum number of differences to record. A nonpositive value records no differences.</param>
        /// <returns>A report containing differences up to the requested limit.</returns>
        public ExcelWorkbookDiffReport CompareWorkbook(ExcelDocument other, int maxDifferences = 200) {
            ArgumentNullException.ThrowIfNull(other);
            var differences = new List<ExcelWorkbookDifference>();
            var otherSheets = other.Sheets.ToDictionary(sheet => sheet.Name, StringComparer.OrdinalIgnoreCase);

            foreach (ExcelSheet sheet in Sheets) {
                if (!otherSheets.TryGetValue(sheet.Name, out ExcelSheet? otherSheet)) {
                    AddDifference(differences, maxDifferences, new ExcelWorkbookDifference("Sheet", "Sheet exists only in left workbook.", sheet.Name));
                    continue;
                }

                CompareSheetValues(sheet, otherSheet, differences, maxDifferences);
                if (differences.Count >= maxDifferences) break;
            }

            var leftNames = new HashSet<string>(Sheets.Select(sheet => sheet.Name), StringComparer.OrdinalIgnoreCase);
            foreach (ExcelSheet sheet in other.Sheets.Where(sheet => !leftNames.Contains(sheet.Name))) {
                AddDifference(differences, maxDifferences, new ExcelWorkbookDifference("Sheet", "Sheet exists only in right workbook.", sheet.Name));
            }

            return new ExcelWorkbookDiffReport(differences);
        }

        /// <summary>
        /// Returns a streaming/read-write contract summary for large workbook workflows.
        /// </summary>
        public ExcelStreamingContractReport GetStreamingContract() {
            ExcelWorkbookInfo snapshot = Inspect();
            int estimatedCellCount = snapshot.Worksheets.Sum(sheet => sheet.Cells.Count);
            string recommendation = HasDeferredDirectDataSetImport || HasDirectDataSetFastSaveState
                ? "Workbook is currently using OfficeIMO direct tabular save state."
                : estimatedCellCount > 500000
                    ? "Use direct DataSet/DataTable writers or reader streaming APIs for this workbook size."
                    : "Standard OfficeIMO workbook APIs are suitable for this workbook size.";
            return new ExcelStreamingContractReport(snapshot.Worksheets.Count, estimatedCellCount, HasDirectDataSetFastSaveState, HasDeferredDirectDataSetImport, recommendation);
        }

        /// <summary>
        /// Inspects data model, Power Query, connection, query table, and external link package parts.
        /// </summary>
        public ExcelDataModelReport InspectDataModel() =>
            ExecuteReadWithoutMaterializing(() => {
                if (TryReadWorkbookObjectPackage(this, static (package, _) => InspectOwnedDataModel(package), out ExcelDataModelReport report)) return report;
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                var seen = new HashSet<Uri>();
                if (workbook.Exists) seen.Add(workbook.Uri);
                return BuildDataModelReport(EnumerateReportParts(workbook.Parts.Select(relationship => relationship.Part),
                    part => part.Parts.Select(relationship => relationship.Part), part => part.Uri, seen)
                    .Select(part => (part.Uri.ToString(), part.ContentType)));
            });

        private static ExcelDataModelReport InspectOwnedDataModel(OfficeOpcPackage package) {
            string workbook = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)
                ?? throw new InvalidOperationException("Workbook part is missing.");
            IEnumerable<string> Children(string part) => package.GetRelationships(part)
                .Select(relationship => relationship.TargetPartName).OfType<string>().Where(package.PartExists);
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { workbook };
            return BuildDataModelReport(EnumerateReportParts(Children(workbook), Children, part => part, seen)
                .Select(part => (part, package.GetContentType(part) ?? string.Empty)));
        }

        private static ExcelDataModelReport BuildDataModelReport(IEnumerable<(string Name, string ContentType)> parts) {
            var details = new List<string>();
            int connection = 0;
            int queryTable = 0;
            int model = 0;
            int external = 0;
            foreach ((string uri, string contentType) in parts) {
                if (contentType.IndexOf("connections", StringComparison.OrdinalIgnoreCase) >= 0) { connection++; details.Add(uri); }
                if (contentType.IndexOf("queryTable", StringComparison.OrdinalIgnoreCase) >= 0) { queryTable++; details.Add(uri); }
                if (contentType.IndexOf("model", StringComparison.OrdinalIgnoreCase) >= 0) { model++; details.Add(uri); }
                if (contentType.IndexOf("externalLink", StringComparison.OrdinalIgnoreCase) >= 0) { external++; details.Add(uri); }
            }

            return new ExcelDataModelReport(connection, queryTable, model, external, details.Distinct(StringComparer.OrdinalIgnoreCase).ToArray());
        }

        private static IEnumerable<T> EnumerateReportParts<T, TKey>(IEnumerable<T> roots,
            Func<T, IEnumerable<T>> children, Func<T, TKey> identity, HashSet<TKey> seen) {
            var stack = new Stack<IEnumerator<T>>();
            stack.Push(roots.GetEnumerator());
            try {
                while (stack.Count != 0) {
                    IEnumerator<T> descendants = stack.Peek();
                    if (!descendants.MoveNext()) {
                        stack.Pop().Dispose();
                        continue;
                    }

                    T part = descendants.Current;
                    if (!seen.Add(identity(part))) continue;
                    yield return part;
                    stack.Push(children(part).GetEnumerator());
                }
            } finally {
                while (stack.Count != 0) stack.Pop().Dispose();
            }
        }

        private void AddDefinedNameDiagnostics(ICollection<ExcelWorkbookDiagnosticIssue> issues) {
            var names = ReadNamedRanges(includeBuiltIn: true, includeHidden: true);
            foreach (var duplicate in names.GroupBy(name => (name.SheetName ?? string.Empty) + "|" + name.Name, StringComparer.OrdinalIgnoreCase).Where(group => group.Count() > 1)) {
                issues.Add(new ExcelWorkbookDiagnosticIssue("DefinedName", OfficeDiagnosticSeverity.Warning, $"Duplicate defined name '{duplicate.First().Name}' in the same scope.", duplicate.First().SheetName, repairAction: "Run workbook doctor with RepairDefinedNames enabled."));
            }

            foreach (ExcelNamedRangeInfo name in names.Where(name => name.Reference.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0)) {
                issues.Add(new ExcelWorkbookDiagnosticIssue("DefinedName", OfficeDiagnosticSeverity.Error, $"Defined name '{name.Name}' contains #REF!.", name.SheetName, repairAction: "Remove or recreate the defined name."));
            }
        }

        private void AddFormulaDiagnostics(ICollection<ExcelWorkbookDiagnosticIssue> issues) {
            foreach (ExcelFormulaCellInfo formula in InspectFormulas(evaluateSupport: false).Formulas) {
                if (formula.HasExternalReference) {
                    issues.Add(new ExcelWorkbookDiagnosticIssue("Formula", OfficeDiagnosticSeverity.Warning, "Formula text contains an opening bracket, which can indicate an external workbook or a structured table reference.", formula.SheetName, formula.CellReference, "Review the formula before automated refresh or distribution."));
                }
                if (formula.IsVolatile) {
                    issues.Add(new ExcelWorkbookDiagnosticIssue("Formula", OfficeDiagnosticSeverity.Information, "Formula uses a volatile function.", formula.SheetName, formula.CellReference));
                }
            }
        }

        private void AddTableDiagnostics(ICollection<ExcelWorkbookDiagnosticIssue> issues) {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in EnumerateWorksheetParts()) {
                foreach (ExcelPartRef tablePart in item.WorksheetPart.PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode table = tablePart.Root;
                    string name = table.Attribute("name") ?? table.Attribute("displayName") ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(name) && !names.Add(name)) {
                        issues.Add(new ExcelWorkbookDiagnosticIssue("Table", OfficeDiagnosticSeverity.Error, $"Duplicate table name '{name}'.", item.SheetName, repairAction: "Rename one table before saving."));
                    }
                }
            }
        }

        private void AddDrawingDiagnostics(ICollection<ExcelWorkbookDiagnosticIssue> issues) {
            foreach (ExcelSheet sheet in Sheets) {
                foreach (ExcelImage image in sheet.Images) {
                    if (image.ToBytes().Length == 0) {
                        issues.Add(new ExcelWorkbookDiagnosticIssue("Drawing", OfficeDiagnosticSeverity.Warning, $"Image '{image.Name}' has no readable image bytes.", sheet.Name, ExcelA1.CellReference(image.RowIndex, image.ColumnIndex)));
                    }
                }
            }
        }

        private void AddConnectionDiagnostics(ICollection<ExcelWorkbookDiagnosticIssue> issues) {
            ExcelDataModelReport dataModel = InspectDataModel();
            if (dataModel.HasDataModelOrQueries) {
                issues.Add(new ExcelWorkbookDiagnosticIssue("DataModel", OfficeDiagnosticSeverity.Information, "Workbook contains connection, query, data-model, or external-link parts that OfficeIMO preserves but does not execute.", repairAction: "Use refresh-on-open metadata or Excel to execute queries."));
            }
        }

        private IEnumerable<(string SheetName, ExcelPartRef WorksheetPart)> EnumerateWorksheetParts() {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            foreach (OfficeXmlNode sheet in workbook.Root.Child(ns, "sheets").Children(ns, "sheet")) {
                string? id = ReadSheetRelationshipId(sheet);
                if (id == null) continue;
                ExcelPartRef part = workbook.GetRequiredPartById(id);
                if (part.Kind == ExcelPartKind.Worksheet) yield return (sheet.Attribute("name") ?? string.Empty, part);
            }
        }

        private static void CompareSheetValues(ExcelSheet left, ExcelSheet right, ICollection<ExcelWorkbookDifference> differences, int maxDifferences) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            string leftRange = ExcelPartRef.Worksheet(left).Root.Child(ns, "dimension").Attribute("ref") ?? string.Empty;
            string rightRange = ExcelPartRef.Worksheet(right).Root.Child(ns, "dimension").Attribute("ref") ?? string.Empty;
            if (!string.Equals(leftRange, rightRange, StringComparison.OrdinalIgnoreCase)) {
                AddDifference(differences, maxDifferences, new ExcelWorkbookDifference("UsedRange", "Used ranges differ.", left.Name, leftValue: leftRange, rightValue: rightRange));
            }


            var rightCells = ExcelWorksheetScan.ReadCells(right.GetOrCreateSheetData())
                .Select(cell => (Reference: cell.Reference, Cell: cell))
                .Where(item => !string.IsNullOrWhiteSpace(item.Reference))
                .ToDictionary(item => item.Reference!, item => item.Cell, StringComparer.OrdinalIgnoreCase);
            SharedStringCache leftStrings = left.BuildCellTextSharedStringSnapshot();
            SharedStringCache rightStrings = right.BuildCellTextSharedStringSnapshot();

            foreach (ExcelWorksheetScan.CellValueView leftCell in ExcelWorksheetScan.ReadCells(left.GetOrCreateSheetData())) {
                if (differences.Count >= maxDifferences) break;
                string? address = leftCell.Reference;
                if (string.IsNullOrWhiteSpace(address)) continue;


                bool hasRightCell = rightCells.TryGetValue(address!, out var rightCell);
                if (hasRightCell) rightCells.Remove(address!);
                string leftValue = left.GetCellText(leftCell, leftStrings);
                string rightValue = hasRightCell ? right.GetCellText(rightCell, rightStrings) : string.Empty;
                string? leftFormula = leftCell.FormulaText;
                string? rightFormula = hasRightCell ? rightCell.FormulaText : null;
                if (!string.Equals(leftValue, rightValue, StringComparison.Ordinal) || !string.Equals(leftFormula, rightFormula, StringComparison.Ordinal)) {
                    AddDifference(differences, maxDifferences, new ExcelWorkbookDifference("Cell", "Cell value or formula differs.", left.Name, address, leftFormula ?? leftValue, rightFormula ?? rightValue));
                }
            }


            foreach (var rightOnly in rightCells) {
                if (differences.Count >= maxDifferences) break;
                string rightValue = right.GetCellText(rightOnly.Value, rightStrings);
                string? rightFormula = rightOnly.Value.FormulaText;
                AddDifference(differences, maxDifferences, new ExcelWorkbookDifference("Cell", "Cell exists only in right workbook.", left.Name, rightOnly.Key, string.Empty, rightFormula ?? rightValue));
            }
        }

        private static void AddDifference(ICollection<ExcelWorkbookDifference> differences, int maxDifferences, ExcelWorkbookDifference difference) {
            if (differences.Count < maxDifferences) differences.Add(difference);
        }
    }
}
