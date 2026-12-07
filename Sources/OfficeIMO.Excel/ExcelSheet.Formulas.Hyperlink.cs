namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Calculates the display value of a HYPERLINK formula.</summary>
        private bool TryEvaluateHyperlink(string arguments, out FormulaArgumentValue result) {
            result = default;
            IReadOnlyList<string> tokens = SplitFormulaArguments(arguments, preserveEmpty: true);
            if (tokens.Count is < 1 or > 2) return false;
            FormulaArgumentValue target = default;
            if (!string.IsNullOrWhiteSpace(tokens[0])
                && (!TryResolveFormulaArgument(tokens[0], out target) || target.IsUnresolvedFormula || target.IsUnevaluatedFormulaCache
                    || HasReadUnevaluatedReferenceMetadataOperand())) return false;
            if (target.IsError) { result = target; return true; }
            string location = FormulaValueToText(target);
            if (location.Length > 255) {
                result = FormulaArgumentValue.Error("#VALUE!");
                return true;
            }
            if (tokens.Count == 1) {
                result = new FormulaArgumentValue(null, location);
                return true;
            }
            FormulaArgumentValue label = default;
            if (!string.IsNullOrWhiteSpace(tokens[1])
                && (!TryResolveFormulaArgument(tokens[1], out label) || label.IsUnresolvedFormula || label.IsUnevaluatedFormulaCache
                    || HasReadUnevaluatedReferenceMetadataOperand())) return false;
            result = label.HasValue ? label.AsScalarValue() : FormulaArgumentValue.FromNumber(0);
            return true;
        }
    }
}
