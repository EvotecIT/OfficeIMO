using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal readonly struct FormulaArgumentValue {
            // Kept to a string, a number and two bytes: every operand and result is copied several times.
            private readonly string? _text;
            private readonly double _number;
            private readonly Flags _flags;
            private readonly byte _sourceCellKind;

            [Flags]
            private enum Flags : byte {
                None = 0,
                Number = 1,
                // A calculated number spells its text only when something reads it.
                TextFromNumber = 2,
                UnresolvedFormula = 4,
                Error = 8,
                Boolean = 16,
                UnevaluatedFormulaCache = 32,
                TextCodeUnits = 64
            }

            private bool Has(Flags flag) => (_flags & flag) != 0;

            internal FormulaArgumentValue(double? number, string? text, bool isUnresolvedFormula = false, bool isError = false,
                ExcelCellDataKind? sourceCellKind = null, bool isBoolean = false, bool isUnevaluatedFormulaCache = false)
                : this(number, text, false, isUnresolvedFormula, isError, sourceCellKind, isBoolean, isUnevaluatedFormulaCache) {
            }

            private FormulaArgumentValue(double? number, string? text, bool textFromNumber, bool isUnresolvedFormula, bool isError,
                ExcelCellDataKind? sourceCellKind, bool isBoolean, bool isUnevaluatedFormulaCache, bool preservesTextCodeUnits = false) {
                _number = number.GetValueOrDefault();
                _text = text;
                _flags = (number.HasValue ? textFromNumber ? Flags.Number | Flags.TextFromNumber : Flags.Number : Flags.None)
                    | (isUnresolvedFormula ? Flags.UnresolvedFormula : Flags.None)
                    | (isError ? Flags.Error : Flags.None)
                    | (isBoolean || sourceCellKind == ExcelCellDataKind.Boolean ? Flags.Boolean : Flags.None)
                    | (isUnevaluatedFormulaCache ? Flags.UnevaluatedFormulaCache : Flags.None)
                    | (preservesTextCodeUnits ? Flags.TextCodeUnits : Flags.None);
                _sourceCellKind = sourceCellKind.HasValue ? (byte)(sourceCellKind.GetValueOrDefault() + 1) : (byte)0;
            }

            /// <summary>
            /// A calculated number whose text is its invariant spelling, the same value as
            /// <c>new FormulaArgumentValue(number, InvariantNumberText.Get(number))</c> without formatting it up front.
            /// </summary>
            internal static FormulaArgumentValue FromNumber(double number, bool isBoolean = false, ExcelCellDataKind? sourceCellKind = null) =>
                new FormulaArgumentValue(number, null, true, false, false, sourceCellKind, isBoolean, false);

            internal static FormulaArgumentValue FromExcelTextSlice(string text, bool preserveCodeUnits) =>
                new FormulaArgumentValue(null, text, false, false, false, null, false, false, preserveCodeUnits);

            internal bool PreservesTextCodeUnits => Has(Flags.TextCodeUnits);

            internal double? Number => Has(Flags.Number) ? _number : null;
            internal string? Text => Has(Flags.TextFromNumber) ? InvariantNumberText.Get(_number) : _text;
            /// <summary>Whether <see cref="Text"/> is the number's invariant spelling, not yet formatted.</summary>
            internal bool IsTextNumberSpelling => Has(Flags.TextFromNumber);
            internal bool IsUnresolvedFormula => Has(Flags.UnresolvedFormula);
            internal bool IsError => Has(Flags.Error);
            internal bool IsBoolean => Has(Flags.Boolean);
            // Preserve referenced cell types for functions whose coercion differs from ordinary numeric arguments.
            internal ExcelCellDataKind? SourceCellKind => _sourceCellKind == 0 ? null : (ExcelCellDataKind)(_sourceCellKind - 1);
            internal bool IsNumericAggregateValue => Number.HasValue
                && SourceCellKind != ExcelCellDataKind.Boolean && SourceCellKind != ExcelCellDataKind.Text;
            internal string? ErrorCode => IsError ? Text : null;
            internal bool HasValue => Number.HasValue || _text != null || IsError;

            internal static FormulaArgumentValue Boolean(bool value) => new FormulaArgumentValue(
                value ? 1d : 0d, value ? "1" : "0", isBoolean: true);

            // Only references apply reference coercion: a direct TRUE argument still counts as numeric.
            internal FormulaArgumentValue AsReferencedValue() => new FormulaArgumentValue(
                Number, _text, Has(Flags.TextFromNumber), IsUnresolvedFormula, IsError,
                IsError ? ExcelCellDataKind.Error : IsBoolean ? ExcelCellDataKind.Boolean : SourceCellKind == ExcelCellDataKind.Text ? ExcelCellDataKind.Text
                    : Number.HasValue ? ExcelCellDataKind.Number
                    : _text != null ? ExcelCellDataKind.Text : ExcelCellDataKind.Blank, IsBoolean, IsUnevaluatedFormulaCache, PreservesTextCodeUnits);

            // Value-returning functions keep their typed payload but do not
            // inherit the source cell's reference-specific aggregate coercion.
            internal FormulaArgumentValue AsScalarValue() => new FormulaArgumentValue(
                Number, _text, Has(Flags.TextFromNumber), IsUnresolvedFormula, IsError, null, IsBoolean, IsUnevaluatedFormulaCache, PreservesTextCodeUnits);
            internal bool IsUnevaluatedFormulaCache => Has(Flags.UnevaluatedFormulaCache);

            internal FormulaArgumentValue WithUnevaluatedFormulaCache() =>
                new FormulaArgumentValue(Number, _text, Has(Flags.TextFromNumber), IsUnresolvedFormula, IsError,
                    SourceCellKind, IsBoolean, true, PreservesTextCodeUnits);

            internal static FormulaArgumentValue UnresolvedFormula() {
                return new FormulaArgumentValue(null, null, isUnresolvedFormula: true);
            }

            internal static FormulaArgumentValue Error(string errorCode) {
                return new FormulaArgumentValue(null, errorCode, isError: true);
            }
        }

        /// <summary>Formula results of one calculation pass and how deep their dependencies go, keyed by sheet number, row and column.</summary>
        internal sealed class FormulaEvaluationResults : Dictionary<long, (FormulaArgumentValue Value, int Depth)> {
            private static long _passes;
            private readonly Dictionary<string, int> _sheetNumbers = new(StringComparer.OrdinalIgnoreCase);

            /// <summary>A number unique to this pass in the process; never zero.</summary>
            internal long Pass { get; } = System.Threading.Interlocked.Increment(ref _passes);

            internal int GetSheetNumber(string sheetName) {
                if (!_sheetNumbers.TryGetValue(sheetName, out int number)) {
                    number = _sheetNumbers.Count + 1;
                    _sheetNumbers.Add(sheetName, number);
                }
                return number;
            }

            // Rows need 21 bits and columns 15, so the sheet number starts at bit 36.
            internal static long Key(int sheet, int row, int column) => ((long)sheet << 36) | ((long)row << 15) | (uint)column;
        }

        private enum FormulaCriteriaOperator {
            Equal,
            NotEqual,
            GreaterThan,
            LessThan,
            GreaterThanOrEqual,
            LessThanOrEqual,
            Blank,
            NotBlank
        }

        private readonly struct FormulaCriteria {
            internal FormulaCriteria(string op, string text, double? number, string? errorCode = null, bool? logical = null) {
                Logical = logical;
                Operator = op;
                Text = text;
                Number = number;
                ErrorCode = errorCode;
                Kind = op switch {
                    ">" => FormulaCriteriaOperator.GreaterThan,
                    "<" => FormulaCriteriaOperator.LessThan,
                    ">=" => FormulaCriteriaOperator.GreaterThanOrEqual,
                    "<=" => FormulaCriteriaOperator.LessThanOrEqual,
                    "<>" => text.Length == 0 ? FormulaCriteriaOperator.NotBlank : FormulaCriteriaOperator.NotEqual,
                    "=" when text.Length == 0 => FormulaCriteriaOperator.Blank,
                    _ => FormulaCriteriaOperator.Equal
                };
                IsTextPattern = text.IndexOf('*') >= 0 || text.IndexOf('?') >= 0 || text.IndexOf('~') >= 0;
            }

            internal string Operator { get; }
            /// <summary>The operator, resolved once so each compared cell switches on a number.</summary>
            internal FormulaCriteriaOperator Kind { get; }
            /// <summary>Whether the text holds a wildcard or escape, found once for every compared cell.</summary>
            internal bool IsTextPattern { get; }
            internal string Text { get; }
            internal double? Number { get; }
            /// <summary>The logical value the criterion names, which only logical cells equal.</summary>
            internal bool? Logical { get; }
            internal string? ErrorCode { get; }
        }
    }
}
