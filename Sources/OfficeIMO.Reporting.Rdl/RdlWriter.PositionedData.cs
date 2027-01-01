using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private bool _positionedGroupsText;

    private Dictionary<string, string> AllocateAliases(IEnumerable<string> names, string prefix) {
        var aliases = new Dictionary<string, string>(StringComparer.Ordinal);
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int generated = 0;
        foreach (string original in names) {
            _token.ThrowIfCancellationRequested();
            string alias = new(original.Take(240).Select(character =>
                char.IsLetterOrDigit(character) ? character : '_').ToArray());
            if (alias.Length == 0 || !char.IsLetter(alias[0])) alias = prefix + "_" + alias;
            while (!used.Add(alias)) alias = prefix + (++generated).ToString(CultureInfo.InvariantCulture);
            aliases.Add(original, alias);
        }
        return aliases;
    }

    private XElement WritePositionedDataset(PositionedBinding binding, string source) {
        var dataset = binding.Dataset;
        if (dataset.Fields.Count == 0 || dataset.FieldTypes is null || dataset.FieldTypes.Count != dataset.Fields.Count) {
            throw new ReportException("RDL_EXPORT_FIELDS", dataset.Name, "Crystal RDL authoring requires the original typed dataset fields.");
        }
        var fields = new XElement(_ns + "Fields", dataset.Fields.Select(field => {
            _token.ThrowIfCancellationRequested();
            if (!dataset.FieldTypes.TryGetValue(field.Key, out Type? type) ||
                (type != typeof(string) && type != typeof(short) && type != typeof(int) && type != typeof(double) &&
                 type != typeof(decimal) && type != typeof(DateTime) && type != typeof(bool))) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_FIELD", field.Key, "The Crystal field type has no qualified RDL binding.");
            }
            XNamespace designer = RdlReader.DesignerNamespace;
            return new XElement(_ns + "Field", new XAttribute("Name", binding.Fields[field.Key]),
                new XElement(_ns + "DataField", field.Value), new XElement(designer + "TypeName", type.FullName));
        }));
        return new XElement(_ns + "DataSet", new XAttribute("Name", dataset.Name), RdlLocalBinding.CreateQuery(_ns, source),
            fields, WritePositionedFilter(binding));
    }

    private XElement? WritePositionedFilter(PositionedBinding binding) {
        var execution = binding.Dataset.Execution;
        if (execution?.HasSelection != true) return null;
        if (execution.Selection is not { } selection) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_FILTER", binding.Dataset.Name,
                "The Crystal record selection has no qualified RDL translation.");
        }
        string field = FieldValue(binding, selection.Field);
        string filter = selection switch {
            ReportRecordSelection.NotNull => $"Not IsNothing({field})",
            ReportRecordSelection.TextEquals text => MatchNonNull($"System.String.CompareOrdinal(CStr({field}), {VbString(text.Value)}) = 0"),
            ReportRecordSelection.TextEqualsParameter text =>
                MatchNonNull($"System.String.CompareOrdinal(CStr({field}), CStr({ParameterValue(binding, text.Parameter)})) = 0"),
            ReportRecordSelection.NumberAtLeastParameter numeric =>
                MatchNonNull($"If(System.Double.IsNaN(CDbl({field})) OrElse System.Double.IsInfinity(CDbl({field})), " +
                    "System.Threading.Tasks.Task.FromException(Of Boolean)(New System.InvalidOperationException(" +
                    VbString("Numeric selection requires a finite field.") + ")).GetAwaiter().GetResult(), " +
                    $"CDbl({field}) >= CDbl({ParameterValue(binding, numeric.Parameter)}))"),
            ReportRecordSelection.TextContainsPatternParameter wildcard => WritePositionedPatternFilter(binding, field, wildcard.Parameter),
            ReportRecordSelection.RowPredicate predicate => WritePositionedScalarFormula(predicate.Test, binding,
                PositionedScope.Detail, "Record Selection", visibilityFallback: "False", recordFilter: true),
            _ => throw new ReportException("RDL_EXPORT_CRYSTAL_FILTER", selection.Field, "The Crystal filter operation has no RDL translation.")
        };
        return new XElement(_ns + "Filters", new XElement(_ns + "Filter",
            new XElement(_ns + "FilterExpression", "=" + filter),
            new XElement(_ns + "Operator", "Equal"),
            new XElement(_ns + "FilterValues", new XElement(_ns + "FilterValue", new XAttribute("DataType", "Boolean"), "true"))));

        string MatchNonNull(string condition) => $"If(IsNothing({field}), False, {condition})";
    }

    private string WritePositionedPatternFilter(PositionedBinding binding, string field, string parameter) {
        string pattern = $"CStr({ParameterValue(binding, parameter)})";
        // Crystal recognizes only ASCII * and ?. Escape the opening bracket before inserting character lists.
        string escaped = pattern;
        foreach (char literal in "[#\uFF0A\uFF1F\uFF03\uFF3B") {
            escaped += $".Replace(\"{literal}\", \"[{literal}]\")";
        }
        string source = $"(\"*\" & {escaped} & \"*\")";
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_WILDCARD_LIMITS", OfficeDiagnosticSeverity.Information,
            "The RDL renderer applies its own execution limits to wildcard selection in place of the Crystal report work limit.",
            binding.Dataset.Name, lossKind: OfficeConversionLossKind.Omission));
        // Crystal LIKE compares the invariant upper-case form of each character; VB Like compares case-sensitively.
        return $"If({pattern}.Length = 0, True, If(IsNothing({field}), False, CStr({field}).ToUpperInvariant() Like {source}.ToUpperInvariant()))";
    }

    private void WritePositionedParameters(XElement root, IReadOnlyList<ReportParameter> parameters, PositionedBinding binding,
        bool includePrintDate, bool optionalPrintDate, bool optionalRefresh) {
        if (parameters.Count == 0 && !includePrintDate && binding.DataRefreshName is null) return;
        var declared = new XElement(_ns + "ReportParameters");
        foreach (var parameter in parameters) {
            _token.ThrowIfCancellationRequested();
            if (parameter.AllowsNull || parameter.AllowsMultipleValues || parameter.AllowsRange || parameter.AllowsCustomValues) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_PARAMETER", parameter.Name,
                    "The Crystal parameter value modes have no qualified RDL representation.");
            }
            string type;
            if (parameter.ValueType == typeof(double)) type = "Float";
            else if (parameter.ValueType == typeof(string)) type = "String";
            else if (parameter.ValueType == typeof(DateTime) && parameter.Choices.Count == 0) type = "DateTime";
            else throw new ReportException("RDL_EXPORT_CRYSTAL_PARAMETER", parameter.Name,
                "The parameter type or choices have no qualified RDL representation.");
            var item = new XElement(_ns + "ReportParameter", new XAttribute("Name", binding.Parameters[parameter.Name]),
                new XElement(_ns + "DataType", type), new XElement(_ns + "Prompt", ParameterText(parameter.Prompt ?? parameter.Name)));
            if (type == "String" && parameter.AcceptsValue(string.Empty)) item.Add(new XElement(_ns + "AllowBlank", true));
            if (parameter.Choices.Count > 0) {
                item.Add(new XElement(_ns + "ValidValues", new XElement(_ns + "ParameterValues", parameter.Choices.Select(choice =>
                    new XElement(_ns + "ParameterValue", new XElement(_ns + "Value", choice.Value is double number
                        ? RdlNumber(number) : ParameterText((string)choice.Value)),
                        new XElement(_ns + "Label", ParameterText(choice.Label)))))));
            }
            bool hasBounds = parameter.Minimum is not null || parameter.Maximum is not null || parameter.MaxLength is not null;
            bool numeric = type == "Float";
            if (hasBounds || (numeric && parameter.Choices.Count == 0)) {
                string requirement = numeric
                    ? hasBounds ? "Supply a finite value within the original Crystal bounds." : "Supply a finite numeric value."
                    : "Supply a value within the original Crystal bounds.";
                _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PARAMETER_LIMITS", OfficeDiagnosticSeverity.Warning,
                    requirement + " The RDL parameter omits these constraints.",
                    parameter.Name, lossKind: OfficeConversionLossKind.Omission));
            }
            if (parameter.SavedValue is not null) {
                _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_SAVED_PARAMETER_CONTEXT", OfficeDiagnosticSeverity.Warning,
                    "Supply an application parameter value. The RDL parameter omits the saved record snapshot context.",
                    parameter.Name, lossKind: OfficeConversionLossKind.Omission));
            }
            declared.Add(item);
        }
        if (includePrintDate) {
            string printDate = binding.PrintDateName;
            declared.Add(EnvironmentParameter(printDate, "Crystal print date", optionalPrintDate));
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PRINT_DATE", OfficeDiagnosticSeverity.Information,
                optionalPrintDate ? "Supply the effective Crystal print date when an active child uses it." :
                    "Supply the effective Crystal print date and time in the generated RDL parameter.",
                printDate));
        }
        if (binding.DataRefreshName is { } dataRefresh) {
            declared.Add(EnvironmentParameter(dataRefresh, "Crystal data retrieval date and time", optionalRefresh));
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_DATA_REFRESH", OfficeDiagnosticSeverity.Information,
                optionalRefresh ? "Supply the local data retrieval date and time when an active child uses it." :
                    "Supply the local date and time at data retrieval in the generated RDL parameter.",
                dataRefresh));
        }
        root.Add(declared);

        XElement EnvironmentParameter(string name, string label, bool optional) => new(_ns + "ReportParameter",
            new XAttribute("Name", name), new XElement(_ns + "DataType", "DateTime"), new XElement(_ns + "Prompt", label),
            optional ? new XElement(_ns + "Nullable", true) : null,
            optional ? new XElement(_ns + "DefaultValue", new XElement(_ns + "Values", new XElement(_ns + "Value", "=Nothing"))) : null);
    }

    private static string ParameterText(string text) =>
        text.Length == 0 || text.TrimStart().StartsWith("=", StringComparison.Ordinal) ? "=" + VbString(text) : text;

    // The RDL Between setting omits the first group. Only project a bound
    // Boolean predicate which is false on the first record and true thereafter.
    private static bool BreaksBetweenGroups(ReportExpressionDefinition? expression) {
        bool invert = false;
        while (expression is ReportExpressionDefinition.LogicalNegation negation) {
            invert = !invert;
            expression = negation.Operand;
        }
        if (expression is not ReportExpressionDefinition.Comparison {
            Kind: ReportComparisonKind.Boolean,
            Operator: ReportComparisonOperator.Equal or ReportComparisonOperator.NotEqual
        } comparison) return false;
        var literal = comparison.Left is ReportExpressionDefinition.FirstRecord ? comparison.Right :
            comparison.Right is ReportExpressionDefinition.FirstRecord ? comparison.Left : null;
        return literal is ReportExpressionDefinition.BooleanLiteral value &&
            value.Value == (invert ^ (comparison.Operator == ReportComparisonOperator.NotEqual));
    }

    private XElement WritePositionedGroup(ReportPositionedGroupItem layout, ReportRecordGroup group, string name,
        IReadOnlyList<XElement> children, PositionedBinding binding) {
        if (layout.BreakCondition is { } condition && !BreaksBetweenGroups(condition.Definition)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_GROUP_BREAK", group.Field,
                "This group page break cannot be expressed as a break between all groups.");
        }
        var (groupElement, sorting) = WriteGroupAndSorts(group, name, binding, layout.BetweenGroups);
        if (group.Minimum is not null) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_FILTER", group.Field, "A group selection requires totals over the pre-selection rows.");
        }
        if (group.TopGroups is not null) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_TOP_GROUP_TIES", OfficeDiagnosticSeverity.Warning,
                "The RDL Top N filter retains all groups tied at the cutoff. The report can contain more groups than the original limit.",
                group.Field, lossKind: OfficeConversionLossKind.Omission));
        }
        if (group is { NamedCurrency: null, IsCalendarMonth: false, NumericKey: null }) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_GROUP_ORDER", OfficeDiagnosticSeverity.Information,
                "The RDL renderer applies its own culture-sensitive ordering before the ordinal group tie-breaker.",
                group.Field, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (layout.KeepTogether) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_KEEP_GROUP_TOGETHER", OfficeDiagnosticSeverity.Warning,
                "The RDL renderer controls group placement. It may split a group or start it on a different page than the original report.",
                group.Field, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (layout.RepeatHeadersOnNewPage && layout.Headers.Count != 0 && layout.Details.Count != 0) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_REPEAT_GROUP_HEADER", OfficeDiagnosticSeverity.Information,
                "The RDL renderer repeats group headers alongside complete detail instances and may place the group's first detail on a different page.",
                group.Field, lossKind: OfficeConversionLossKind.Approximation));
        }
        return new XElement(_ns + "TablixMember", groupElement, sorting,
            layout.KeepTogether ? new XElement(_ns + "KeepTogether", true) : null, new XElement(_ns + "TablixMembers", children));
    }

    private (XElement Group, XElement Sorting) WriteGroupAndSorts(ReportRecordGroup group, string name,
        PositionedBinding binding, ReportPageBreak betweenGroups = ReportPageBreak.None) {
        if (group.OrderKey is not null && !group.IgnoresSortPunctuation) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_GROUP", group.Field, "The Crystal group sort operation has no qualified RDL translation.");
        }
        string field = group.NumericKey is not null ? PositionedNumericGroupKey(group, binding) : FieldValue(binding, group.Field);
        string text = $"CStr({field})";
        bool namedCurrency = group.NamedCurrency is not null;
        string identity = group.NumericKey is not null ? field : group.IsCalendarMonth
            ? $"If(IsNothing({field}), 0, CDate({field}).Year * 12 + CDate({field}).Month)"
            : namedCurrency ? PositionedNamedCurrencyIndex(group, binding) : PositionedOrdinalTextKey(field);
        string primary = namedCurrency || group.IsCalendarMonth || group.NumericKey is not null ? identity
            : group.IgnoresSortPunctuation ? $"Replace(Replace({text}, \"'\", \"\"), \"-\", \"\")" : text;
        var groupElement = new XElement(_ns + "Group", new XAttribute("Name", name),
            new XElement(_ns + "GroupExpressions", new XElement(_ns + "GroupExpression", "=" + identity)));
        if (betweenGroups != ReportPageBreak.None) {
            groupElement.Add(new XElement(_ns + "PageBreak", new XElement(_ns + "BreakLocation", "Between"),
                betweenGroups == ReportPageBreak.BeforeBandAndRestartNumbering
                    ? new XElement(_ns + "ResetPageNumber", true) : null));
        }
        XElement? ranking = null;
        if (group.TopGroups is { } top) {
            if (top.Count <= 0 || binding.Dataset.FieldTypes?.TryGetValue(top.SummaryField, out Type? type) != true || type != typeof(decimal)) {
                throw new ReportException("RDL_EXPORT_CRYSTAL_TOP_GROUPS", group.Field, "The ranked group filter requires a positive count and a Currency sum.");
            }
            string value = PositionedCurrencySum(binding, top.SummaryField);
            groupElement.Add(new XElement(_ns + "Filters", new XElement(_ns + "Filter",
                new XElement(_ns + "FilterExpression", value), new XElement(_ns + "Operator", "TopN"),
                new XElement(_ns + "FilterValues", new XElement(_ns + "FilterValue", new XAttribute("DataType", "Integer"), top.Count)))));
            ranking = new XElement(_ns + "SortExpression", new XElement(_ns + "Value", value), new XElement(_ns + "Direction", "Descending"));
        }
        return (groupElement, new XElement(_ns + "SortExpressions",
            ranking, new XElement(_ns + "SortExpression", new XElement(_ns + "Value", "=" + primary)),
            primary == identity ? null : new XElement(_ns + "SortExpression", new XElement(_ns + "Value", "=" + identity))));
    }

    private string PositionedNumericGroupKey(ReportRecordGroup group, PositionedBinding binding, string? scope = null) {
        if (group.NumericKey?.Definition is not { } definition) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_GROUP", group.Field, "The calculated Number key has no qualified RDL translation.");
        }
        string value = WritePositionedScalarFormula(definition, binding, PositionedScope.Detail, group.Field, datasetSummand: true);
        return scope is null ? value : RequireGroupExpressionLength($"First({value}, {VbString(scope)})", group.Field);
    }

    private static string PositionedCurrencySum(PositionedBinding binding, string field) {
        string aggregate = $"Sum(CDec({FieldValue(binding, field)}))";
        return $"=If(IsNothing({aggregate}), CDec(0), {aggregate})";
    }

    private string PositionedGroupMonthText(PositionedBinding binding, string field) {
        string first = $"First({FieldValue(binding, field)}, {VbString(binding.GroupName!)})";
        return $"If(IsNothing({first}), CStr(Nothing), {PositionedFormatMonth(first)})";
    }

    private string PositionedFormatMonth(string value) {
        _positionedFormatsDates = true;
        return $"CDate({value}).ToString({VbString(ReportExpressionDefinition.MonthText.Format)}, System.Globalization.CultureInfo.CurrentCulture)";
    }

    private string PositionedOrdinalTextKey(string field) {
        _positionedGroupsText = true;
        // A big-endian ordinal key avoids collation-dependent equality and rejects malformed UTF-16.
        // Null keeps its own group, distinct from empty text.
        return $"If(IsNothing({field}), Nothing, System.BitConverter.ToString((New System.Text.UnicodeEncoding(True, False, True)).GetBytes(CStr({field}))))";
    }

    private static string FieldValue(PositionedBinding binding, string name) =>
        binding.Fields.TryGetValue(name, out string? alias) ? $"Fields!{alias}.Value" :
        throw new ReportException("RDL_EXPORT_CRYSTAL_FIELD", name, "The Crystal field does not belong to the exported dataset.");

    private static string ParameterValue(PositionedBinding binding, string name) =>
        binding.Parameters.TryGetValue(name, out string? alias) ? $"Parameters!{alias}.Value" :
        throw new ReportException("RDL_EXPORT_CRYSTAL_PARAMETER", name, "The Crystal expression references an undeclared parameter.");

    private static string RdlNumber(double number) => !double.IsNaN(number) && !double.IsInfinity(number)
        ? number.ToString("G17", CultureInfo.InvariantCulture)
        : throw new ReportException("RDL_EXPORT_EXPRESSION", "Number", "An RDL numeric literal must be finite.");

    private static string VbString(string text) {
        var terms = new List<string>();
        int start = 0;
        for (int index = 0; index < text.Length; index++) {
            char character = text[index];
            // Keep XML-invalid units and Visual Basic line breaks and alternate quote delimiters out of the expression source.
            if (!char.IsControl(character) && !char.IsSurrogate(character) &&
                character is not ('\u201C' or '\u201D' or '\u2028' or '\u2029' or '\uFF02' or '\uFFFE' or '\uFFFF')) continue;
            if (index > start) terms.Add(Quoted(text.Substring(start, index - start)));
            terms.Add(VbCharacter(character));
            start = index + 1;
        }
        if (terms.Count == 0) return Quoted(text);
        if (start < text.Length) terms.Add(Quoted(text.Substring(start)));
        return string.Join(" & ", terms);

        static string Quoted(string value) => "\"" + value.Replace("\"", "\"\"") + "\"";
    }

    private static string VbCharacter(char character) =>
        "ChrW(" + ((int)character).ToString(CultureInfo.InvariantCulture) + ")";
}
