namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private readonly struct FormulaSheetSpan {
            internal readonly IReadOnlyList<ExcelFormulaSheetEntry> Sheets;
            internal readonly int First;
            internal readonly int Last;
            internal readonly ExcelReference Reference;

            internal FormulaSheetSpan(IReadOnlyList<ExcelFormulaSheetEntry> sheets, int first, int last,
                ExcelReference reference) {
                Sheets = sheets;
                First = first;
                Last = last;
                Reference = reference;
            }
        }

        private static bool AcceptsThreeDimensionalFormulaArguments(string name) =>
            name is "SUM" or "AVERAGE" or "AVERAGEA" or "COUNT" or "COUNTA" or "MIN" or "MINA" or "MAX" or "MAXA"
                or "PRODUCT" or "STDEV.S" or "STDEV.P" or "VAR.S" or "VAR.P";

        private static bool MayBeDirectFormulaSheetSpan(string token) {
            int qualifierEnd = token.LastIndexOf('!');
            return qualifierEnd > 0 && token.IndexOf(':', 0, qualifierEnd) >= 0;
        }

        private bool TryGetFormulaSheetSpan(string token, out FormulaSheetSpan span, out bool isThreeDimensional) {
            span = default;
            isThreeDimensional = false;
            ExcelSheet scope = this;
            FormulaDefinedNameResolutionCatalog? catalog = null;
            HashSet<string>? active = null;
            List<string>? entered = null;
            try {
                for (int expansion = 0; expansion < MaxFormulaDefinedNameExpansionDepth; expansion++) {
                    if (MayBeDirectFormulaSheetSpan(token)
                        && ExcelReference.TryParse(token, out ExcelReference? reference)
                        && ExcelReference.TryGetThreeDimensionalSheetRange(reference!.Qualifier,
                            out string firstSheet, out string lastSheet)) {
                        isThreeDimensional = true;
                        catalog ??= GetFormulaDefinedNameCatalog();
                        if (!catalog.TryGetSheet(firstSheet, out int first, out _)
                            || !catalog.TryGetSheet(lastSheet, out int last, out _)) return false;
                        span = new FormulaSheetSpan(catalog.Sheets, Math.Min(first, last), Math.Max(first, last), reference);
                        return true;
                    }

                    if (!TrySplitQualifiedReference(token, out _, out string name) || !IsFormulaDefinedNameToken(name)
                        || ExcelA1.TryParseCellReferenceFast(name, out _, out _)) return false;
                    catalog ??= GetFormulaDefinedNameCatalog();
                    if (!scope.TryGetDefinedNameReference(catalog, token, out ExcelSheet defaultSheet,
                        out string definition, out string identity)) return false;
                    active ??= (_formulaEvaluationGuardState ??= new FormulaEvaluationGuardState()).ActiveDefinedNames;
                    if (active.Count >= MaxFormulaDefinedNameExpansionDepth || !active.Add(identity)) return false;
                    (entered ??= new List<string>()).Add(identity);
                    scope = defaultSheet;
                    token = definition;
                }
                return false;
            } finally {
                if (entered != null)
                    foreach (string identity in entered) active!.Remove(identity);
            }
        }

        private bool TryResolveThreeDimensionalArgument(string token, ICollection<FormulaArgumentValue> values,
            ref int remainingCellBudget, out bool isThreeDimensional) {
            int firstQualifierEnd = token.IndexOf('!');
            if (firstQualifierEnd > 0 && token.IndexOf('!', firstQualifierEnd + 1) >= 0
                && ExcelFormulaReferenceRewriter.TrySplitRepeatedQualifiedEndpoints(token, out string qualifier,
                    out _, out _, out _)
                && ExcelReference.TryGetThreeDimensionalSheetRange(qualifier, out _, out _)) {
                // Excel preserves both qualifiers during edits and reports a value error for this syntax.
                isThreeDimensional = true;
                values.Add(FormulaArgumentValue.Error("#VALUE!"));
                return true;
            }
            if (!TryGetFormulaSheetSpan(token, out FormulaSheetSpan span, out isThreeDimensional)) {
                if (!isThreeDimensional) return false;
                values.Add(FormulaArgumentValue.Error("#REF!"));
                return true;
            }
            span.Reference.GetBounds(out int top, out int left, out int bottom, out int right);
            if (!TryGetFormulaRangeCellCount(top, left, bottom, right, out int count)) return false;
            int worksheets = 0;
            for (int index = span.First; index <= span.Last; index++)
                if (span.Sheets[index].IsWorksheet) worksheets++;
            if ((long)count * worksheets > remainingCellBudget) return false;

            for (int index = span.First; index <= span.Last; index++) {
                ExcelFormulaSheetEntry entry = span.Sheets[index];
                if (!entry.IsWorksheet) continue;
                ExcelSheet target = string.Equals(entry.Name, Name, StringComparison.OrdinalIgnoreCase)
                    ? this : CreateFormulaReferenceSheet(entry);
                if (!TryReadFormulaRangeValues(target, top, left, bottom, right, out var cells, ref remainingCellBudget)) return false;
                foreach (FormulaArgumentValue cell in cells) {
                    if (cell.IsUnresolvedFormula || cell.IsUnevaluatedFormulaCache) return false;
                    values.Add(cell);
                }
            }
            return true;
        }

        private bool TryAddThreeDimensionalDependencies(string token, ISet<string> dependencies) {
            if (!TryGetFormulaSheetSpan(token, out FormulaSheetSpan span, out _)) return false;
            string address = span.Reference.ToString(ExcelReferenceStyle.A1);
            address = address.Substring(address.LastIndexOf('!') + 1).Replace("$", string.Empty);
            for (int index = span.First; index <= span.Last; index++) {
                ExcelFormulaSheetEntry sheet = span.Sheets[index];
                if (sheet.IsWorksheet && sheet.Name != null) dependencies.Add($"{sheet.Name}!{address}");
            }
            return true;
        }
    }
}
