using OfficeIMO.Internal;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReport {
    /// <summary>Finds names in the reports in a local directory and lists each report's blockers.</summary>
    /// <param name="directory">A trusted directory tree. The inventory skips links and reparse points.</param>
    /// <param name="name">A case-insensitive substring, or null to return all names.</param>
    /// <param name="recurse">Include child directories.</param>
    /// <param name="options">Read limits, paper options and an optional caller-supplied format key. The default uses untrusted limits.</param>
    /// <param name="cancellationToken">Cancels enumeration or inspection.</param>
    /// <remarks>
    /// Includes every RPT, even if a file cannot be read or contains no matching name, and any subfolder that cannot be read.
    /// Results contain untrusted names, including table aliases in qualified field bindings. A table alias
    /// does not identify a physical database table. Search never reads saved rows or opens a connection.
    /// </remarks>
    public static IReadOnlyList<ReportSearchResult> Search(string directory, string? name = null, bool recurse = false,
        CrystalReportLoadOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (name?.Length > 256) throw new ArgumentOutOfRangeException(nameof(name));
        var settings = options?.Clone() ?? CrystalReportLoadOptions.UntrustedDefaults;
        settings.Validate();
        settings.UseSavedData = false;
        var limits = settings.EffectiveLimits();
        var query = new ReferenceSearch(name);
        var format = new ReportFormat(Format.Name, [".rpt"], (source, token) => {
            byte[] bytes = OfficeLegacyImportBuffer.ReadAll(source, limits, token);
            ReportInventoryInspection? readiness = null;
            try {
                var definition = InspectDefinition(bytes, settings, limits, token, result => readiness = result);
                return query.Collect(definition, readiness!, token);
            } catch (NotSupportedException) {
                return new ReportInventoryInspection(Finding: new ReportInventoryFinding("CRYSTAL_INVENTORY_UNKNOWN_DEFINITION",
                    ReportInventoryStatus.Unknown));
            }
        });
        var inventory = ReportInventory.Scan(directory, new ReportInventoryOptions {
            Formats = [format], Recurse = recurse, MaxDegreeOfParallelism = 1, MaxEntries = int.MaxValue, MaxFileBytes = limits.InputByteBudget()
        }, cancellationToken);
        var matches = new List<ReportSearchResult>();
        foreach (var entry in inventory.Entries) {
            cancellationToken.ThrowIfCancellationRequested();
            matches.Add(new ReportSearchResult(entry));
        }
        return new ReportReadOnlyList<ReportSearchResult>(matches);
    }

    private sealed class ReferenceSearch(string? search) {
        // Bound retained results across the entire directory as well as each file.
        private int _characters = 16_000_000;
        private int _matches = 100_000;

        internal ReportInventoryInspection Collect(CrystalReportDefinition definition, ReportInventoryInspection inspection,
            CancellationToken token) {
            var results = new List<ReportReference>();
            var reports = new HashSet<CrystalReportDefinition>();
            int available = _characters;
            bool incomplete = false;
            bool overflow = false;
            Visit("Report", definition);

            // Charge only the names we retain. Rejecting a large result must
            // leave room for later files and keep this file's other findings.
            var gaps = new List<string>();
            if (incomplete) gaps.Add("CRYSTAL_SEARCH_EXPRESSION_UNSUPPORTED");
            if (overflow) gaps.Add("REPORT_INVENTORY_INSPECTION_LIMIT");
            else {
                _characters = available;
                _matches -= results.Count;
            }
            return inspection with {
                References = overflow ? [] : new ReportReadOnlyList<ReportReference>(results),
                SearchGaps = new ReportReadOnlyList<string>(gaps),
                DefinitionGaps = new ReportReadOnlyList<string>(inspection.DefinitionGaps.Concat(
                    definition.Findings.Select(f => f.Code)).Distinct(StringComparer.Ordinal))
            };

            void Visit(string scope, CrystalReportDefinition report) {
                token.ThrowIfCancellationRequested();
                if (!reports.Add(report)) return;
                var seen = new HashSet<(ReportReferenceKind Kind, string Name)>();
                foreach (var field in report.Fields) Add(ReportReferenceKind.Field, field.Name);
                foreach (var field in report.SavedFields) Bound(field.Name, (0, field.FieldIndex));
                foreach (var parameter in report.Parameters) {
                    Add(ReportReferenceKind.Parameter, parameter.Name);
                    if (parameter.Declaration.Lookup is { } lookup) Bound(lookup.Field, (0, lookup.Ordinal));
                }
                foreach (var formula in report.Formulas) {
                    Add(ReportReferenceKind.Formula, formula.Name);
                    var declared = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var reference in formula.Operands) {
                        declared.Add(reference.Name);
                        Bound(reference.Name, (reference.Pool, reference.Index));
                    }
                    // Some source references are missing from the dependency directory.
                    // Tokenize without binding so comments and string literals stay inert.
                    if (formula.Syntax is not (CrystalFormulaSyntax.Crystal or CrystalFormulaSyntax.Basic)) {
                        incomplete = true;
                        continue;
                    }
                    var tokens = new CrystalFormulaTokens(formula.Expression, "Formula", formula.Syntax == CrystalFormulaSyntax.Basic);
                    try {
                        while (true) {
                            token.ThrowIfCancellationRequested();
                            var part = tokens.Read();
                            if (part.Kind == CrystalFormulaTokens.TokenKind.End) break;
                            if (part.Kind == CrystalFormulaTokens.TokenKind.Field && !declared.Contains(part.Text)) Operand(part.Text);
                        }
                    } catch (ReportException) {
                        incomplete = true;
                    }
                }
                foreach (var field in report.SqlExpressions) Add(ReportReferenceKind.Field, field.Name);
                foreach (var reference in report.SqlOperands) {
                    if (reference.FieldIndex is int index) Bound(reference.Name, (0, index));
                    else {
                        // A verified, quoted projection has one separator and no field slot.
                        // A leading special character belongs to the quoted table name.
                        Add(ReportReferenceKind.Field, reference.Name);
                        Add(ReportReferenceKind.Table, reference.Name.Substring(0, reference.Name.IndexOf('.')));
                    }
                }
                foreach (var order in report.Groups.Concat(report.Sorts)) Key(order);
                foreach (var total in report.Summaries.Concat(report.RunningTotals)) Measure(total);
                foreach (var section in report.Sections) {
                    token.ThrowIfCancellationRequested();
                    foreach (var condition in section.Conditions) Operand(condition.Formula);
                    foreach (var item in section.Objects) Item(item);
                }
                foreach (var item in report.UnplacedObjects) Item(item);
                for (int i = 0; i < report.Subreports.Count; i++) {
                    var child = report.Subreports[i];
                    foreach (var link in child.Bindings) Bound(link.SourceReference, ((int)link.SourceKind, link.SourceOrdinal));
                    if (child.Definition is { } nested) Visit(FormattableString.Invariant($"{scope}/Subreports[{i}]"), nested);
                }

                void Item(CrystalReportObject item) {
                    token.ThrowIfCancellationRequested();
                    Bound(item.Field, item.Binding);
                    foreach (var run in item.Runs) Bound(run.Field, run.Binding);
                    foreach (var condition in item.Conditions) Operand(condition.Formula);
                    foreach (var order in item.Groups) Key(order);
                    foreach (var total in item.Measures) Measure(total);
                    foreach (var cell in item.CrossTabCells) Item(cell.Content);
                }

                void Key(CrystalOrder order) {
                    Bound(order.Field, order.Binding);
                    if (order.Parent is { } parent) Bound(parent.Name, (parent.Pool, parent.Index));
                    Operand(order.OrderFormula);
                }

                void Measure(CrystalTotal total) {
                    Bound(total.Field, total.Binding);
                    if (total.Change is { } change) Bound(change.Name, (change.Pool, change.Index));
                }

                // A displayed summary or group caption can contain a qualified
                // name. Only a database binding supplies a table in that case.
                void Bound(string? name, (int Pool, int Index)? binding) {
                    token.ThrowIfCancellationRequested();
                    if (binding is not { } target || string.IsNullOrEmpty(name)) return;
                    if (target.Pool is 1 or 5) {
                        Operand(name);
                        return;
                    }
                    if (target.Pool != 0) return;
                    Add(ReportReferenceKind.Field, name!);
                    if ((uint)target.Index >= (uint)report.Fields.Count) return;
                    string field = report.Fields[target.Index].Name;
                    int separator = name!.Length - field.Length - 1;
                    if (separator > 0 && name[separator] == '.' && name.EndsWith(field, StringComparison.Ordinal))
                        Add(ReportReferenceKind.Table, name.Substring(0, separator));
                }

                void Operand(string? field) {
                    token.ThrowIfCancellationRequested();
                    if (string.IsNullOrEmpty(field)) return;
                    if (field![0] is '@' or '?') {
                        Add(field[0] == '@' ? ReportReferenceKind.Formula : ReportReferenceKind.Parameter, field.Substring(1));
                    } else if (field[0] is not ('#' or '%') && field.IndexOf('.') is > 0) {
                        Add(ReportReferenceKind.Field, field);
                        // Without a binding, a dot could be part of the alias
                        // or the field name. Keep the operand but do not guess.
                        int separator = field.IndexOf('.');
                        if (separator == field.LastIndexOf('.') && separator < field.Length - 1)
                            Add(ReportReferenceKind.Table, field.Substring(0, separator));
                        else incomplete = true;
                    }
                }

                void Add(ReportReferenceKind kind, string value) {
                    token.ThrowIfCancellationRequested();
                    if (overflow || value.Length == 0 || search is not null && value.IndexOf(search, StringComparison.OrdinalIgnoreCase) < 0
                        || !seen.Add((kind, value))) return;
                    if (results.Count == _matches || available < value.Length) {
                        overflow = true;
                        return;
                    }
                    available -= value.Length;
                    results.Add(new ReportReference(scope, kind, value));
                }
            }
        }
    }
}
