using System.Data;
using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Severity assigned to workbook diagnostics and compliance findings.
    /// </summary>
    public enum ExcelFindingSeverity {
        /// <summary>Informational observation that does not require correction.</summary>
        Info,
        /// <summary>Potential compatibility, fidelity, or accessibility concern.</summary>
        Warning,
        /// <summary>Invalid or unsafe workbook state.</summary>
        Error
    }
    /// <summary>
    /// A diagnostic issue discovered in an Excel workbook.
    /// </summary>
    public sealed class ExcelWorkbookDiagnosticIssue {
        internal ExcelWorkbookDiagnosticIssue(string category, ExcelFindingSeverity severity, string message, string? sheetName = null, string? address = null, string? repairAction = null) {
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
        public ExcelFindingSeverity Severity { get; }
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
        public bool HasErrors => Issues.Any(issue => issue.Severity == ExcelFindingSeverity.Error);
        /// <summary>Gets whether the report contains a warning.</summary>
        public bool HasWarnings => Issues.Any(issue => issue.Severity == ExcelFindingSeverity.Warning);
    }

    /// <summary>
    /// Options for workbook diagnostic scans and safe repairs.
    /// </summary>
    public sealed class ExcelWorkbookDoctorOptions {
        /// <summary>Gets or sets whether to check workbook package and worksheet structure.</summary>
        /// <remarks>Use <see cref="ExcelDocument.ValidateDocument"/> for structural validation with version-aware markup compatibility.</remarks>
        public bool ValidateOpenXml { get; set; } = true;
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
    /// Formula metadata discovered during workbook analysis.
    /// </summary>
    public sealed class ExcelFormulaInfo {
        internal ExcelFormulaInfo(string sheetName, string address, string formula, IReadOnlyList<string> references, IReadOnlyList<string> functions, bool hasExternalReference, bool isVolatile) {
            SheetName = sheetName;
            Address = address;
            Formula = formula;
            References = references;
            Functions = functions;
            HasExternalReference = hasExternalReference;
            IsVolatile = isVolatile;
        }

        /// <summary>Gets the containing worksheet name.</summary>
        public string SheetName { get; }
        /// <summary>Gets the formula cell address.</summary>
        public string Address { get; }
        /// <summary>Gets the formula text without a leading equals sign.</summary>
        public string Formula { get; }
        /// <summary>Gets distinct cell and range references found in the formula.</summary>
        public IReadOnlyList<string> References { get; }
        /// <summary>Gets distinct function names found in the formula.</summary>
        public IReadOnlyList<string> Functions { get; }
        /// <summary>Gets whether the formula text contains an opening bracket, which can indicate an external workbook or a structured table reference.</summary>
        public bool HasExternalReference { get; }
        /// <summary>Gets whether the formula uses a known volatile function.</summary>
        public bool IsVolatile { get; }
    }

    /// <summary>
    /// Workbook formula intelligence report.
    /// </summary>
    public sealed class ExcelFormulaAnalysisReport {
        internal ExcelFormulaAnalysisReport(IReadOnlyList<ExcelFormulaInfo> formulas) {
            Formulas = formulas;
        }

        /// <summary>Gets analyzed formulas in workbook order.</summary>
        public IReadOnlyList<ExcelFormulaInfo> Formulas { get; }
        /// <summary>Gets the total number of formulas.</summary>
        public int FormulaCount => Formulas.Count;
        /// <summary>Gets the number of formulas using known volatile functions.</summary>
        public int VolatileFormulaCount => Formulas.Count(formula => formula.IsVolatile);
        /// <summary>Gets the number of formulas whose text contains an opening bracket, including external-workbook and structured table references.</summary>
        public int ExternalReferenceCount => Formulas.Count(formula => formula.HasExternalReference);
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
            BuiltIn = builtIn;
        }

        /// <summary>Gets the defined name.</summary>
        public string Name { get; }
        /// <summary>Gets the formula or range reference assigned to the name.</summary>
        public string Reference { get; }
        /// <summary>Gets the worksheet scope, or <see langword="null"/> for workbook scope.</summary>
        public string? SheetName { get; }
        /// <summary>Gets whether Excel hides the name from normal user interfaces.</summary>
        public bool Hidden { get; }
        /// <summary>Gets whether the name uses Excel's built-in <c>_xlnm.</c> prefix.</summary>
        public bool BuiltIn { get; }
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
    /// Accessibility and compliance finding.
    /// </summary>
    public sealed class ExcelAccessibilityFinding {
        internal ExcelAccessibilityFinding(string category, ExcelFindingSeverity severity, string message, string? sheetName = null, string? address = null) {
            Category = category;
            Severity = severity;
            Message = message;
            SheetName = sheetName;
            Address = address;
        }

        /// <summary>Gets the accessibility category.</summary>
        public string Category { get; }
        /// <summary>Gets the finding severity.</summary>
        public ExcelFindingSeverity Severity { get; }
        /// <summary>Gets the human-readable explanation.</summary>
        public string Message { get; }
        /// <summary>Gets the affected worksheet name, when applicable.</summary>
        public string? SheetName { get; }
        /// <summary>Gets the affected cell or range address, when applicable.</summary>
        public string? Address { get; }
    }

    /// <summary>
    /// Workbook accessibility and compliance report.
    /// </summary>
    public sealed class ExcelAccessibilityReport {
        internal ExcelAccessibilityReport(IReadOnlyList<ExcelAccessibilityFinding> findings) {
            Findings = findings;
        }

        /// <summary>Gets accessibility and compliance findings.</summary>
        public IReadOnlyList<ExcelAccessibilityFinding> Findings { get; }
        /// <summary>Gets whether the report contains a warning or error.</summary>
        public bool HasWarnings => Findings.Any(finding => finding.Severity != ExcelFindingSeverity.Info);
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
        private static class WorkbookIntelligenceFunctions {
            internal static readonly HashSet<string> Volatile = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
                "NOW", "TODAY", "RAND", "RANDBETWEEN", "OFFSET", "INDIRECT", "INFO", "CELL"
            };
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
            if (options.ValidateOpenXml) {
                foreach (ExcelPackageStructureIssue issue in ValidateCurrentStructure(maximumErrors: 50)) {
                    issues.Add(new ExcelWorkbookDiagnosticIssue("OpenXml", ExcelFindingSeverity.Error, issue.Message,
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
        /// Analyzes formulas for references, opening brackets that may indicate special references, and volatile functions.
        /// </summary>
        public ExcelFormulaAnalysisReport AnalyzeFormulas() {
            var formulas = new List<ExcelFormulaInfo>();
            foreach (ExcelSheet sheet in Sheets) {
                foreach (ExcelFormulaCell cell in sheet.EnumerateFormulaCells()) {
                    string? formulaText = cell.FormulaText;
                    if (string.IsNullOrWhiteSpace(formulaText)) continue;

                    string address = cell.Reference ?? string.Empty;
                    ExcelFormulaSyntaxTree syntaxTree = ExcelFormulaSyntaxTree.Parse(formulaText!);
                    var references = syntaxTree.Nodes
                        .OfType<ExcelFormulaReferenceSyntax>()
                        .Select(reference => reference.Text)
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .ToArray();
                    var functions = syntaxTree.Nodes
                        .OfType<ExcelFormulaFunctionSyntax>()
                        .Select(function => function.Name)
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .ToArray();

                    formulas.Add(new ExcelFormulaInfo(
                        sheet.Name,
                        address,
                        formulaText!,
                        references,
                        functions,
                        formulaText!.IndexOf('[') >= 0,
                        functions.Any(function => WorkbookIntelligenceFunctions.Volatile.Contains(function))));
                }
            }

            return new ExcelFormulaAnalysisReport(formulas);
        }

        /// <summary>
        /// Returns all workbook and sheet-scoped defined names with scope and hidden metadata.
        /// </summary>
        public IReadOnlyList<ExcelNamedRangeInfo> ListNamedRanges(bool includeBuiltIn = true, bool includeHidden = true) =>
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

            bool hidden = ListNamedRanges(includeBuiltIn: true, includeHidden: true)
                .FirstOrDefault(item => string.Equals(item.Name, oldName, StringComparison.OrdinalIgnoreCase)
                    && string.Equals(item.SheetName, scope?.Name, StringComparison.OrdinalIgnoreCase))?.Hidden ?? false;

            string validatedName = NormalizeDefinedName(newName, validationMode);
            string validatedReference = scope == null
                ? NormalizeRange(reference, validationMode)
                : NormalizeLocalNamedRange(scope, reference, validationMode);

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
            var names = ListNamedRanges(includeBuiltIn: true, includeHidden: true);
            foreach (var duplicate in names.GroupBy(name => (name.SheetName ?? string.Empty) + "|" + name.Name, StringComparer.OrdinalIgnoreCase).Where(group => group.Count() > 1)) {
                issues.Add(new ExcelWorkbookDiagnosticIssue("DefinedName", ExcelFindingSeverity.Warning, $"Duplicate defined name '{duplicate.First().Name}' in the same scope.", duplicate.First().SheetName, repairAction: "Run workbook doctor with RepairDefinedNames enabled."));
            }

            foreach (ExcelNamedRangeInfo name in names.Where(name => name.Reference.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0)) {
                issues.Add(new ExcelWorkbookDiagnosticIssue("DefinedName", ExcelFindingSeverity.Error, $"Defined name '{name.Name}' contains #REF!.", name.SheetName, repairAction: "Remove or recreate the defined name."));
            }
        }

        private void AddFormulaDiagnostics(ICollection<ExcelWorkbookDiagnosticIssue> issues) {
            foreach (ExcelFormulaInfo formula in AnalyzeFormulas().Formulas) {
                if (formula.HasExternalReference) {
                    issues.Add(new ExcelWorkbookDiagnosticIssue("Formula", ExcelFindingSeverity.Warning, "Formula text contains an opening bracket, which can indicate an external workbook or a structured table reference.", formula.SheetName, formula.Address, "Review the formula before automated refresh or distribution."));
                }
                if (formula.IsVolatile) {
                    issues.Add(new ExcelWorkbookDiagnosticIssue("Formula", ExcelFindingSeverity.Info, "Formula uses a volatile function.", formula.SheetName, formula.Address));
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
                        issues.Add(new ExcelWorkbookDiagnosticIssue("Table", ExcelFindingSeverity.Error, $"Duplicate table name '{name}'.", item.SheetName, repairAction: "Rename one table before saving."));
                    }
                }
            }
        }

        private void AddDrawingDiagnostics(ICollection<ExcelWorkbookDiagnosticIssue> issues) {
            foreach (ExcelSheet sheet in Sheets) {
                foreach (ExcelImage image in sheet.Images) {
                    if (image.ToBytes().Length == 0) {
                        issues.Add(new ExcelWorkbookDiagnosticIssue("Drawing", ExcelFindingSeverity.Warning, $"Image '{image.Name}' has no readable image bytes.", sheet.Name, ExcelA1.CellReference(image.RowIndex, image.ColumnIndex)));
                    }
                }
            }
        }

        private void AddConnectionDiagnostics(ICollection<ExcelWorkbookDiagnosticIssue> issues) {
            ExcelDataModelReport dataModel = InspectDataModel();
            if (dataModel.HasDataModelOrQueries) {
                issues.Add(new ExcelWorkbookDiagnosticIssue("DataModel", ExcelFindingSeverity.Info, "Workbook contains connection, query, data-model, or external-link parts that OfficeIMO preserves but does not execute.", repairAction: "Use refresh-on-open metadata or Excel to execute queries."));
            }
        }

        private IEnumerable<(string SheetName, ExcelPartRef WorksheetPart)> EnumerateWorksheetParts() {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            foreach (OfficeXmlNode sheet in workbook.Root.Child(ns, "sheets").Children(ns, "sheet")) {
                string? id = sheet.Attribute(OfficeXmlNamespaces.Relationships, "id");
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
