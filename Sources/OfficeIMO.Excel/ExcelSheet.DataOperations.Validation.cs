using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Maximum character count supported by an Excel data-validation formula.</summary>
        public const int MaxDataValidationFormulaLength = 255;

        /// <summary>The most characters of a typed list kept from another format: Excel's 8,192 for a formula, less the call that joins the parts in XLSB.</summary>
        internal const int MaxLongValidationListLength = 8064;

        private const int ValidationNamespace = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>
        /// Applies a list validation to the specified A1 range using explicit items.
        /// </summary>
        internal void CreateDataValidationList(string a1Range, IEnumerable<string> items, bool allowBlank = true,
            int maximumLength = MaxDataValidationFormulaLength) {
            if (string.IsNullOrWhiteSpace(a1Range)) throw new ArgumentNullException(nameof(a1Range));
            ArgumentNullException.ThrowIfNull(items);

            string formula = BuildInlineValidationListFormula(items, maximumLength);

            AppendStandardDataValidation(a1Range, ExcelDataValidationType.List, null, formula, null, allowBlank, null, null);
        }

        /// <summary>
        /// Applies a list validation to the specified A1 range using a workbook or sheet-local named range.
        /// </summary>
        internal void CreateDataValidationListNamedRange(string a1Range, string namedRange, bool allowBlank = true) {
            if (string.IsNullOrWhiteSpace(a1Range)) throw new ArgumentNullException(nameof(a1Range));
            if (string.IsNullOrWhiteSpace(namedRange)) throw new ArgumentNullException(nameof(namedRange));

            var normalizedNamedRange = namedRange.Trim();
            if (!normalizedNamedRange.StartsWith("=", StringComparison.Ordinal)) {
                normalizedNamedRange = "=" + normalizedNamedRange;
            }
            string sourceName = normalizedNamedRange.Substring(1).Trim();
            if (sourceName.Length > 0) EnsureOneListRange(_excelDocument.GetNamedRangeText(sourceName, this), nameof(namedRange));
            if (normalizedNamedRange.Length > MaxDataValidationFormulaLength) {
                throw new ArgumentException(
                    $"The validation source exceeds Excel's {MaxDataValidationFormulaLength}-character formula limit.",
                    nameof(namedRange));
            }

            AppendStandardDataValidation(a1Range, ExcelDataValidationType.List, null, normalizedNamedRange, null, allowBlank, null, null);
        }

        /// <summary>
        /// Applies a list validation to the specified A1 range using a referenced worksheet range.
        /// When <paramref name="sourceSheetName"/> is omitted, the current worksheet is used.
        /// </summary>
        internal void CreateDataValidationListRange(string a1Range, string sourceA1Range, string? sourceSheetName = null, bool allowBlank = true) {
            if (string.IsNullOrWhiteSpace(a1Range)) throw new ArgumentNullException(nameof(a1Range));
            if (string.IsNullOrWhiteSpace(sourceA1Range)) throw new ArgumentNullException(nameof(sourceA1Range));

            var normalizedSourceRange = sourceA1Range.Trim();
            if (normalizedSourceRange.StartsWith("=", StringComparison.Ordinal)) {
                normalizedSourceRange = normalizedSourceRange.Substring(1).Trim();
            }

            EnsureOneListRange(normalizedSourceRange, nameof(sourceA1Range));

            string formulaRange;
            if (string.IsNullOrWhiteSpace(sourceSheetName)) {
                formulaRange = normalizedSourceRange;
            } else {
                var effectiveSheetName = sourceSheetName!.Trim();
                formulaRange = ExcelChartUtils.EnsureSheetQualifiedRange(effectiveSheetName, normalizedSourceRange);
            }
            var formula = "=" + formulaRange;
            if (formula.Length > MaxDataValidationFormulaLength) {
                throw new ArgumentException(
                    $"The validation source exceeds Excel's {MaxDataValidationFormulaLength}-character formula limit.",
                    nameof(sourceA1Range));
            }

            AppendStandardDataValidation(a1Range, ExcelDataValidationType.List, null, formula, null, allowBlank, null, null);
        }

        /// <summary>
        /// Applies a whole number validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationWholeNumber(string a1Range, ExcelDataValidationOperator @operator, int formula1, int? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = InvariantNumberText.Get(formula1);
            string? f2 = formula2.HasValue ? InvariantNumberText.Get(formula2.Value) : null;
            ValidationAdd(a1Range, ExcelDataValidationType.Whole, @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a decimal number validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationDecimal(string a1Range, ExcelDataValidationOperator @operator, double formula1, double? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = InvariantNumberText.Get(formula1);
            string? f2 = formula2.HasValue ? InvariantNumberText.Get(formula2.Value) : null;
            ValidationAdd(a1Range, ExcelDataValidationType.Decimal, @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a date validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationDate(string a1Range, ExcelDataValidationOperator @operator, DateTime formula1, DateTime? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(formula1, _excelDocument.DateSystem));
            string? f2 = formula2.HasValue ? InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(formula2.Value, _excelDocument.DateSystem)) : null;
            ValidationAdd(a1Range, ExcelDataValidationType.Date, @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a time validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationTime(string a1Range, ExcelDataValidationOperator @operator, TimeSpan formula1, TimeSpan? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(formula1));
            string? f2 = formula2.HasValue ? InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(formula2.Value)) : null;
            ValidationAdd(a1Range, ExcelDataValidationType.Time, @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a text length validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationTextLength(string a1Range, ExcelDataValidationOperator @operator, int formula1, int? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = formula1.ToString(System.Globalization.CultureInfo.InvariantCulture);
            string? f2 = formula2?.ToString(System.Globalization.CultureInfo.InvariantCulture);
            ValidationAdd(a1Range, ExcelDataValidationType.TextLength, @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a custom formula validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationCustomFormula(string a1Range, string formula, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            if (string.IsNullOrWhiteSpace(formula)) throw new ArgumentNullException(nameof(formula));
            ValidationAdd(a1Range, ExcelDataValidationType.Custom, null, formula, null, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>Adds a rule of any kind whose operands are formulas.</summary>
        internal void AddFormulaDataValidation(string a1Range, ExcelDataValidationType type, ExcelDataValidationOperator? @operator, string formula1, string? formula2, bool allowBlank) =>
            ValidationAdd(a1Range, type, @operator, formula1, formula2, allowBlank, null, null);

        private void ValidationAdd(string a1Range, ExcelDataValidationType type, ExcelDataValidationOperator? @operator, string formula1, string? formula2, bool allowBlank, string? errorTitle, string? errorMessage) {
            if (string.IsNullOrWhiteSpace(a1Range)) throw new ArgumentNullException(nameof(a1Range));
            if (string.IsNullOrWhiteSpace(formula1)) throw new ArgumentNullException(nameof(formula1));
            if (formula1.Length > MaxDataValidationFormulaLength) {
                throw new ArgumentException(
                    $"The validation formula exceeds Excel's {MaxDataValidationFormulaLength}-character limit.",
                    nameof(formula1));
            }
            if (formula2 != null && formula2.Length > MaxDataValidationFormulaLength) {
                throw new ArgumentException(
                    $"The validation formula exceeds Excel's {MaxDataValidationFormulaLength}-character limit.",
                    nameof(formula2));
            }

            bool requiresTwo = @operator == ExcelDataValidationOperator.Between || @operator == ExcelDataValidationOperator.NotBetween;
            if (requiresTwo && formula2 == null) throw new ArgumentNullException(nameof(formula2));

            AppendStandardDataValidation(a1Range, type, @operator, formula1, formula2, allowBlank, errorTitle, errorMessage);
        }

        private void AppendStandardDataValidation(string range, ExcelDataValidationType type, ExcelDataValidationOperator? @operator,
            string formula1, string? formula2, bool allowBlank, string? errorTitle, string? errorMessage) {
            bool showError = !string.IsNullOrEmpty(errorTitle) || !string.IsNullOrEmpty(errorMessage);
            AppendDataValidationRule(new ExcelDataValidation {
                Range = range,
                Type = type,
                Operator = @operator,
                AllowBlank = allowBlank,
                ShowErrorMessage = showError,
                ErrorTitle = showError ? errorTitle : null,
                Error = showError ? errorMessage : null,
                Formula1 = formula1,
                Formula2 = formula2
            });
        }

        internal void AppendDataValidation(Func<OfficeXmlNode, OfficeXmlNode> create) {
            using var preserveDirectDataSet = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
            WriteLockWorksheetPreparationOnly(() => {
                OfficeXmlNode worksheet = WorksheetMetadataRoot;
                OfficeXmlNode validations = worksheet.Child(ValidationNamespace, "dataValidations");
                if (validations.IsNone) {
                    validations = worksheet.CreateElement(ValidationNamespace, "dataValidations");
                    InsertDataValidations(worksheet, validations);
                }

                uint? storedCount = ReadLayoutUInt32(validations, "count");
                uint count = storedCount ?? CountDataValidations(validations);
                OfficeXmlNode last = validations.LastChild;
                validations.InsertBefore(create(validations), last.Is(ValidationNamespace, "extLst") ? last : default);
                validations.SetUInt32Attribute("count", count + 1U);
            });
        }

        private static uint CountDataValidations(OfficeXmlNode container) {
            uint count = 0U;
            foreach (OfficeXmlNode _ in container.Children(ValidationNamespace, "dataValidation")) count++;
            return count;
        }

        /// <summary>Excel accepts one range only as the source of a list.</summary>
        private static void EnsureOneListRange(string? source, string parameterName) {
            if (source != null && HasTopLevelComma(source)) {
                throw new ArgumentException("A validation list reads one range. Put the items next to each other, or pass them as a list.", parameterName);
            }
        }

        /// <summary>True for a comma that joins references, which can be names too. One in quotes, a call, an array or a table reference does not.</summary>
        private static bool HasTopLevelComma(string formula) {
            char quote = '\0';
            int depth = 0, brackets = 0;
            for (int index = 0; index < formula.Length; index++) {
                char current = formula[index];
                if (quote != '\0') {
                    // A doubled quote closes and opens again.
                    if (current == quote) quote = '\0';
                } else if (brackets > 0) {
                    // A column name holds any character; an apostrophe there escapes the one after it.
                    if (current == '\'') index++;
                    else if (current == '[') brackets++;
                    else if (current == ']') brackets--;
                } else if (current is '\'' or '"') quote = current;
                else if (current == '[') brackets++;
                else if (current is '(' or '{') depth++;
                else if (current is ')' or '}') depth--;
                else if (current == ',' && depth == 0) return true;
            }
            return false;
        }

        private static string BuildInlineValidationListFormula(IEnumerable<string> items, int maximumLength) {
            var builder = new StringBuilder(MaxDataValidationFormulaLength);
            builder.Append('"');
            bool first = true;
            foreach (string? item in items) {
                if (!first) builder.Append(',');
                first = false;
                string value = item ?? string.Empty;
                if (value.IndexOf(',') >= 0) {
                    throw new ArgumentException(
                        "Inline validation-list items cannot contain commas; use a range or named range source instead.",
                        nameof(items));
                }
                foreach (char character in value) {
                    builder.Append(character);
                    if (character == '"') builder.Append('"');
                    if (builder.Length - 1 > maximumLength) ThrowInlineListTooLong(maximumLength);
                }
                if (builder.Length - 1 > maximumLength) ThrowInlineListTooLong(maximumLength);
            }
            builder.Append('"');
            return builder.ToString();
        }

        private static void ThrowInlineListTooLong(int maximumLength) => throw new ArgumentException(
            $"The inline validation list exceeds Excel's {maximumLength}-character formula limit.",
            "items");

        private static void InsertDataValidations(OfficeXmlNode worksheet, OfficeXmlNode validations) {
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (child.NamespaceId != ValidationNamespace) continue;
                if (child.LocalName is "hyperlinks" or "printOptions" or "pageMargins" or "pageSetup" or "headerFooter"
                    or "rowBreaks" or "colBreaks" or "customProperties" or "cellWatches" or "ignoredErrors" or "smartTags"
                    or "drawing" or "legacyDrawing" or "legacyDrawingHF" or "drawingHF" or "picture" or "oleObjects"
                    or "controls" or "webPublishItems" or "tableParts" or "pivotTableParts" or "extLst") {
                    worksheet.InsertBefore(validations, child);
                    return;
                }
            }
            worksheet.Append(validations);
        }
    }
}
