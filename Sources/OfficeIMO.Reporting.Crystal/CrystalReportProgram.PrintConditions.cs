using System.Xml;
using OfficeIMO.Reporting.Model;
using TokenKind = OfficeIMO.Reporting.Crystal.CrystalFormulaTokens.TokenKind;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    private void ReadPrintCondition(int ordinal, string name, string source, (string Name, int Pool, int Index)[] references,
        CrystalRecordReader metadata, CrystalRecordReader body, CrystalRecordReader wrapper, bool isVersionEleven, bool isVersionFourteen) {
        int selector = body.ReadNarrow();
        var property = (selector, name) switch {
            (1, "Font_Color") => CrystalPrintProperty.FontColor,
            (2, "Back_Color") => CrystalPrintProperty.BackgroundColor,
            (2, "Section_Back_Color") => CrystalPrintProperty.SectionBackgroundColor,
            (22, "New_Page_Before") => CrystalPrintProperty.NewPageBefore,
            (22, "Object_Visibility") => CrystalPrintProperty.ObjectVisibility,
            (22, "Section_Visibility") => CrystalPrintProperty.SectionVisibility,
            (23, "Display_String") => CrystalPrintProperty.DisplayString,
            (23, "Tool_Tip_Text") => CrystalPrintProperty.ToolTip,
            _ => throw Unsupported($"Print condition '{name}'")
        };
        Require(wrapper.Matches([0, 0, 0, 0]) && body.Remaining == 18, "Print condition record shape");
        byte[] attributes = body.ReadBytes(18);
        // The language marker is independent of the field and summary flags.
        // Leave it in the strict attribute check for properties without a Basic evaluator.
        bool basic = attributes[14] == 1 &&
            property is CrystalPrintProperty.DisplayString or CrystalPrintProperty.ObjectVisibility or
                CrystalPrintProperty.SectionVisibility or CrystalPrintProperty.NewPageBefore or CrystalPrintProperty.SectionBackgroundColor
                or CrystalPrintProperty.FontColor;
        bool IsAttributes(params int[] allowed) => attributes.Select((value, index) =>
            value == (allowed.Contains(index) || basic && index == 14 ? 1 : 0)).All(match => match);
        var condition = new CrystalPrintCondition(name, property, source, references) { BasicSyntax = basic };
        switch (property) {
            case CrystalPrintProperty.NewPageBefore:
                Require(references.Length == 0 && source.Length != 0
                    && metadata.Matches([8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]) && IsAttributes(5), "Conditional page-break attributes");
                break;
            case CrystalPrintProperty.BackgroundColor:
                Require(references.Length == 0 && source.Length != 0
                    && metadata.Matches([6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]) && IsAttributes(), "Conditional background attributes");
                break;
            case CrystalPrintProperty.SectionBackgroundColor:
                bool usesXiRecordNumber = isVersionEleven && references.Length == 1 && IsAttributes(5);
                bool recordColor = !isVersionEleven && references.Length == 1
                    && references[0] == ("Record Number", 3, 13) && IsAttributes(5);
                bool printCounterBackground = isVersionFourteen && references.Length == 1 && references[0].Pool == 1 && IsAttributes(5);
                bool calculatedBackground = isVersionFourteen && references.Length == 1 && references[0].Pool == 1 && IsAttributes(1);
                Require(metadata.Matches([6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8])
                    && (references.Length == 0 ? IsAttributes() : usesXiRecordNumber || recordColor || printCounterBackground || calculatedBackground || IsAttributes(5, 15)),
                    "Conditional section background attributes");
                condition = condition with {
                    UsesXiRecordNumber = usesXiRecordNumber,
                    UsesPrintCounter = printCounterBackground,
                    UsesCalculatedBackgroundPredicate = calculatedBackground
                };
                break;
            case CrystalPrintProperty.FontColor:
                bool groupSummary = references.Length == 1 && IsAttributes(1, 3);
                Require(source.Length != 0 && metadata.Matches([6, 0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8])
                    && (groupSummary || (references.Length == 0 ? IsAttributes() : IsAttributes(1))), "Conditional font attributes");
                condition = condition with { UsesGroupSummary = groupSummary };
                break;
            case CrystalPrintProperty.ObjectVisibility:
            case CrystalPrintProperty.SectionVisibility:
                bool recordVisibility = (isVersionEleven || isVersionFourteen) && property == CrystalPrintProperty.ObjectVisibility
                    && IsAttributes(5) && references.Length == 1 && references[0] == ("Record Number", 3, isVersionEleven ? 8 : 13);
                bool allowsPageNumber = property == CrystalPrintProperty.SectionVisibility
                    && references.Length == 1 && references[0] is ("Page Number", 3, 17) && IsAttributes(5);
                bool repeatedHeader = (isVersionEleven || isVersionFourteen) && property == CrystalPrintProperty.SectionVisibility
                    && references.Length == 0 && IsAttributes(5);
                bool groupName = isVersionFourteen && property == CrystalPrintProperty.SectionVisibility && IsAttributes(5, 9)
                    && references.Length == 2 && references[0] == ("Group #1 Name", 4, 0) && references[1].Pool == 5;
                bool scopedVisibility = property == CrystalPrintProperty.SectionVisibility
                    && references.Select(r => r.Pool).SequenceEqual(new[] { 5, 2, 5, 0 }) && IsAttributes(1, 3, 9);
                Require(metadata.Matches([8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]) &&
                    (recordVisibility || groupName || repeatedHeader || scopedVisibility || allowsPageNumber || (references.Length == 0 ? IsAttributes() : IsAttributes() || IsAttributes(1)
                        || IsAttributes(1, 3) || IsAttributes(1, 9) || IsAttributes(1, 9, 15) || IsAttributes(15)
                        || ((property == CrystalPrintProperty.SectionVisibility || (isVersionFourteen && references.Length == 1
                            && references[0].Pool == 1)) && IsAttributes(1, 15)))),
                    "Conditional object visibility attributes");
                condition = condition with {
                    UsesRecordNumber = recordVisibility, UsesRepeatedHeader = repeatedHeader,
                    AllowsPageNumber = allowsPageNumber, UsesGroupName = groupName, UsesFooterCount = scopedVisibility,
                    AllowsReportTotal = isVersionFourteen && property == CrystalPrintProperty.ObjectVisibility
                        && references.Length == 1 && references[0].Pool == 1 && IsAttributes(1, 3)
                };
                break;
            case CrystalPrintProperty.DisplayString:
                bool stringField = IsAttributes(1, 9);
                bool currentNumber = IsAttributes(1, 15);
                bool gridDisplay = isVersionFourteen && currentNumber && references.Length == 0;
                Require(source.Length != 0 && (currentNumber
                    ? (gridDisplay || references.Length == 1 && references[0].Pool == 0)
                        && metadata.Matches([11, 0, 140, 0, 0, 0, 1, 0, 0, 0, 1, 24])
                    : references.Length == 2 && (stringField
                        ? metadata.Matches([11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254])
                        : IsAttributes(1) && metadata.Matches([11, 0, 152, 0, 0, 0, 1, 0, 0, 0, 1, 48]))),
                    "Conditional display string attributes");
                condition = condition with {
                    DisplaysCurrentNumber = currentNumber,
                    GridDisplay = gridDisplay,
                    DisplayFieldType = stringField ? CrystalSavedFieldType.String : CrystalSavedFieldType.Number
                };
                break;
            case CrystalPrintProperty.ToolTip:
                Require(references.Length == 0 && IsAttributes(), "Static field tooltip attributes");
                condition = ReadStaticToolTip(condition, metadata);
                break;
        }
        _printConditions.Add(ordinal, condition);
    }

    private static CrystalPrintCondition ReadStaticToolTip(CrystalPrintCondition condition, CrystalRecordReader metadata) {
        var tokens = new CrystalFormulaTokens(condition.Source, condition.Name);
        var text = tokens.Read();
        Require(text.Kind == TokenKind.String && tokens.Read().Kind == TokenKind.End, "Static field tooltip formula");
        bool empty = text.Text.Length == 0;
        // The producer can retain deferred String storage for a cleared tooltip.
        bool deferred = empty && metadata.Remaining == 12 && metadata.PeekByte(2) == 255;
        Require(deferred ? metadata.Matches([11, 0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254])
            : ReadDeclarativeType(metadata, text.Text.Length + 1) == CrystalSavedFieldType.String, "Static field tooltip value metadata");
        try {
            XmlConvert.VerifyXmlChars(text.Text);
        } catch (XmlException ex) {
            throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", condition.Name, "The tooltip contains invalid text characters.", ex);
        }
        return condition with { ToolTip = empty ? null : text.Text, IsEmpty = empty };
    }

    private void BindPrintConditions(CancellationToken token, IReadOnlyList<CrystalCrossTabBinding> crossTabs) {
        var summaries = new Dictionary<int, ReportRecordSummary>(_sums.Count);
        foreach (var sum in _sums) {
            token.ThrowIfCancellationRequested();
            summaries.Add(sum.Index, sum);
        }
        foreach (int ordinal in _printConditions.Keys.ToArray()) {
            token.ThrowIfCancellationRequested();
            var condition = _printConditions[ordinal];
            if (condition.Property is not (CrystalPrintProperty.NewPageBefore or CrystalPrintProperty.ObjectVisibility or CrystalPrintProperty.SectionVisibility
                or CrystalPrintProperty.FontColor or CrystalPrintProperty.SectionBackgroundColor or CrystalPrintProperty.DisplayString)) continue;
            CrystalCrossTabBinding? grid = null;
            if (condition.GridDisplay) {
                Require(crossTabs.Count == 1 && crossTabs[0].Definition.IsSimpleSum
                    && crossTabs[0].ValueField.Type == CrystalSavedFieldType.Number, "Cross-tab display scope");
                grid = crossTabs[0];
            }
            try {
                _printConditions[ordinal] = BindPrintCondition(ordinal, condition, summaries, grid);
            } catch (ReportException ex) when (ex.Code == "CRYSTAL_DATA_UNSUPPORTED") {
                string location = ex.Location == "Contents" ? condition.Name : ex.Location;
                _printConditions[ordinal] = condition with { BindingError = $"{location}. {ex.Message}" };
            }
        }
    }

    private CrystalPrintCondition BindPrintCondition(int slot, CrystalPrintCondition condition,
        IReadOnlyDictionary<int, ReportRecordSummary> summaries, CrystalCrossTabBinding? grid) {
        if (!condition.BasicSyntax && !condition.GridDisplay && !condition.UsesRepeatedHeader && condition.References.Length == 0 &&
            new CrystalFormulaTokens(condition.Source, condition.Name).Read().Kind == TokenKind.End)
            return condition with { IsEmpty = true };
        var references = new Dictionary<string, (string Name, int Pool, int Index)>(StringComparer.OrdinalIgnoreCase);
        foreach (var reference in condition.References) {
            Require(!references.ContainsKey(reference.Name), "Duplicate print condition dependency");
            references.Add(reference.Name, reference);
        }
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        string? groupField = null;
        if (condition.UsesGroupSummary) {
            Require(_group is not null, "Conditional font group scope");
            groupField = _group!.Field;
        }
        CrystalDeclarativeFormula.Operand ResolveFooterCount(ReportSummaryOperation operation, string field, string? group) {
            Require(operation == ReportSummaryOperation.Count && group is not null
                && _group is { Child: null, NumericKey: null, NamedCurrency: null, IsCalendarMonth: false }
                && StringComparer.OrdinalIgnoreCase.Equals(group, _group.Field), "Group footer count scope");
            string symbol = "Count of " + field;
            if (!references.TryGetValue(symbol, out var reference) || reference.Pool != 2
                || !summaries.TryGetValue(reference.Index, out var summary)
                || summary is not { InGroup: true, Operation: ReportSummaryOperation.Count, Calculation: null, AsPercentageOfReport: false }
                || reference.Name != "Count of " + summary.Field) {
                throw Unsupported("Group footer count binding");
            }
            used.Add(symbol);
            return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, false,
                (scope, _) => scope.GroupSummary(reference.Index) is int count ? (double)count
                    : throw Unsupported("Missing group footer count"), IsInteger: true);
        }
        if (condition.Property is CrystalPrintProperty.FontColor or CrystalPrintProperty.ObjectVisibility) {
            var inputs = references.Values.ToDictionary(reference => reference.Name, reference => {
                var kind = condition.UsesGroupSummary || (condition.Property == CrystalPrintProperty.ObjectVisibility && reference.Pool == 2)
                    ? CrystalDeclarativeFormula.ReferenceKind.ReportSummary
                    : condition.UsesRecordNumber ? CrystalDeclarativeFormula.ReferenceKind.Counter : CrystalDeclarativeFormula.ReferenceKind.Field;
                return (kind, ResolveInput(reference.Name, kind));
            }, StringComparer.OrdinalIgnoreCase);
            return condition with { Inputs = new CrystalPrintCondition.FieldInputs(slot, inputs, groupField) };
        }
        var formula = CrystalDeclarativeFormula.CompilePrint(condition, ResolveInput, condition.UsesFooterCount ? ResolveFooterCount : null, grid);
        Require(used.Count == references.Count, "Unused print condition dependency");
        return condition with { Formula = formula };

        CrystalDeclarativeFormula.Operand ResolveInput(string symbol, CrystalDeclarativeFormula.ReferenceKind kind) {
            if (kind == CrystalDeclarativeFormula.ReferenceKind.GroupName) {
                Require(condition.UsesGroupName && _group is { Child: null, NamedCurrency: null, NumericKey: null }
                    && string.Equals(symbol, _group.Field, StringComparison.OrdinalIgnoreCase)
                    && _fields.Any(field => field.Name == _group.Field && field.Type == CrystalSavedFieldType.String),
                    "The section formula requires the declared text group");
                used.Add("Group #1 Name");
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.String, false,
                    (scope, _) => scope.GroupKey ?? throw Unsupported("Missing group name"),
                    Definition: new ReportExpressionDefinition.GroupKey());
            }
            bool declared = references.TryGetValue(symbol, out var reference);
            if (condition.UsesRecordNumber && kind == CrystalDeclarativeFormula.ReferenceKind.Counter) {
                Require(declared, "Undeclared visibility counter");
                used.Add(symbol);
                return DeclarativeOperand(reference, _ => throw Unsupported("Unresolved record number"));
            }
            if (condition.Property == CrystalPrintProperty.SectionBackgroundColor && !condition.UsesCalculatedBackgroundPredicate) {
                Require(kind == (condition.UsesPrintCounter ? CrystalDeclarativeFormula.ReferenceKind.Field :
                    CrystalDeclarativeFormula.ReferenceKind.Counter), "Unqualified section background record number");
                int expectedOrdinal = condition.UsesXiRecordNumber ? 8 : 13;
                bool matches = condition.UsesPrintCounter
                    ? reference.Pool == 1 && _computedFields.TryGetValue(reference.Index, out var counter)
                        && counter.IsPrintCounter && reference.Name == "@" + counter.Name
                    : reference == ("Record Number", 3, expectedOrdinal);
                Require(declared && matches, "Unqualified section background record number");
                used.Add(symbol);
                return DeclarativeOperand(("Record Number", 3, expectedOrdinal),
                    _ => throw Unsupported("Unresolved section counter"));
            }
            if (condition.AllowsPageNumber && kind == CrystalDeclarativeFormula.ReferenceKind.Counter) {
                Require(declared && reference is ("Page Number", 3, 17),
                    "Unqualified section visibility page number");
                used.Add(symbol);
                return DeclarativeOperand(reference, _ => throw Unsupported("Unresolved page number"));
            }
            if (kind == CrystalDeclarativeFormula.ReferenceKind.ReportSummary) {
                var sum = declared && reference.Pool == 2 && summaries.TryGetValue(reference.Index, out var bound) ? bound : null;
                if (condition.UsesGroupSummary) {
                    Require(sum is { Operation: ReportSummaryOperation.Sum, InGroup: true, GroupLevel: 1, AsPercentageOfReport: false, Calculation: null }
                        && reference.Name == "Sum of " + sum.Field
                        && _fields.Any(field => field.Name == sum.Field && field.Type == CrystalSavedFieldType.Currency),
                        "Conditional font requires a grouped Currency summary");
                    used.Add(symbol);
                    return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Currency, false,
                        (scope, _) => scope.GroupSummary(reference.Index),
                        Definition: new ReportExpressionDefinition.Sum(sum!.Field, InGroup: true));
                }
                Require(sum is { Operation: ReportSummaryOperation.Sum, InGroup: false, Calculation: not null } && reference.Name == "Sum of " + sum.Field,
                    "Unqualified print visibility summary");
                used.Add(symbol);
                return new CrystalDeclarativeFormula.Operand(CrystalSavedFieldType.Number, false,
                    (scope, _) => scope.RecordSummary(CrystalLayoutReader.DatasetName, reference.Index),
                    Definition: ReportNumericSum.DescribeDatasetSum(CrystalLayoutReader.DatasetName, sum!.Calculation!));
            }
            Require(declared && kind == CrystalDeclarativeFormula.ReferenceKind.Field && reference.Pool is 0 or 1 or 5,
                "Undeclared or unqualified print condition dependency");
            used.Add(symbol);
            if (condition.UsesFooterCount && reference.Pool == 0) {
                var field = Resolve(reference);
                Require(field.Type == CrystalSavedFieldType.String, "Group footer text predicate");
                // A footer reads the final selected record, while Count spans the whole group.
                return new CrystalDeclarativeFormula.Operand(field.Type, false,
                    (scope, _) => ReportScope.Field(scope.Rows.Count == 0 ? null : scope.Rows[scope.Rows.Count - 1], field.Name));
            }
            return DeclarativeOperand(reference, slot => _computedFields.TryGetValue(slot, out var field)
                ? field : throw Unsupported("Unresolved print condition calculated field"));
        }
    }

    internal static CrystalPrintCondition BindFieldCondition(CrystalPrintCondition condition,
        CrystalPrintCondition.FieldInputs inputs, CrystalSavedFieldType? type) {
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var formula = CrystalDeclarativeFormula.CompilePrint(condition, ReadField,
            condition.UsesGroupSummary ? ReadSum : null, fieldType: type);
        Require(used.Count == inputs.Arguments.Count, "Unused print condition dependency");
        return condition with { Inputs = null, Formula = formula };

        CrystalDeclarativeFormula.Operand ReadField(string symbol, CrystalDeclarativeFormula.ReferenceKind kind) {
            if (!inputs.Arguments.TryGetValue(symbol, out var input) || kind != input.Kind)
                throw Unsupported("Undeclared or unqualified print condition dependency");
            used.Add(symbol);
            return input.Value;
        }

        CrystalDeclarativeFormula.Operand ReadSum(ReportSummaryOperation operation, string field, string? group) {
            Require(operation == ReportSummaryOperation.Sum && group is not null &&
                string.Equals(inputs.Group, group, StringComparison.OrdinalIgnoreCase), "The sum does not reference its declared group field");
            return ReadField("Sum of " + field, CrystalDeclarativeFormula.ReferenceKind.ReportSummary);
        }
    }
}
