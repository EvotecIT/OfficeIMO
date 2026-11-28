using DocumentFormat.OpenXml.Spreadsheet;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Maximum character count supported by an Excel data-validation formula.</summary>
        public const int MaximumDataValidationFormulaLength = 255;

        private const int ValidationNamespace = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>
        /// Applies a list validation to the specified A1 range using explicit items.
        /// </summary>
        internal void CreateDataValidationList(string a1Range, IEnumerable<string> items, bool allowBlank = true) {
            if (string.IsNullOrWhiteSpace(a1Range)) throw new ArgumentNullException(nameof(a1Range));
            ArgumentNullException.ThrowIfNull(items);

            string formula = BuildInlineValidationListFormula(items);

            AppendStandardDataValidation(a1Range, "list", null, formula, null, allowBlank, null, null);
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
            if (normalizedNamedRange.Length > MaximumDataValidationFormulaLength) {
                throw new ArgumentException(
                    $"The validation source exceeds Excel's {MaximumDataValidationFormulaLength}-character formula limit.",
                    nameof(namedRange));
            }

            AppendStandardDataValidation(a1Range, "list", null, normalizedNamedRange, null, allowBlank, null, null);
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

            string formulaRange;
            if (string.IsNullOrWhiteSpace(sourceSheetName)) {
                formulaRange = normalizedSourceRange;
            } else {
                var effectiveSheetName = sourceSheetName!.Trim();
                formulaRange = ExcelChartUtils.EnsureSheetQualifiedRange(effectiveSheetName, normalizedSourceRange);
            }
            var formula = "=" + formulaRange;
            if (formula.Length > MaximumDataValidationFormulaLength) {
                throw new ArgumentException(
                    $"The validation source exceeds Excel's {MaximumDataValidationFormulaLength}-character formula limit.",
                    nameof(sourceA1Range));
            }

            AppendStandardDataValidation(a1Range, "list", null, formula, null, allowBlank, null, null);
        }

        /// <summary>
        /// Applies a whole number validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationWholeNumber(string a1Range, ExcelDataValidationOperator @operator, int formula1, int? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = InvariantNumberText.Get(formula1);
            string? f2 = formula2.HasValue ? InvariantNumberText.Get(formula2.Value) : null;
            ValidationAdd(a1Range, "whole", @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a decimal number validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationDecimal(string a1Range, ExcelDataValidationOperator @operator, double formula1, double? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = InvariantNumberText.Get(formula1);
            string? f2 = formula2.HasValue ? InvariantNumberText.Get(formula2.Value) : null;
            ValidationAdd(a1Range, "decimal", @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a date validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationDate(string a1Range, ExcelDataValidationOperator @operator, DateTime formula1, DateTime? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(formula1, _excelDocument.DateSystem));
            string? f2 = formula2.HasValue ? InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(formula2.Value, _excelDocument.DateSystem)) : null;
            ValidationAdd(a1Range, "date", @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a time validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationTime(string a1Range, ExcelDataValidationOperator @operator, TimeSpan formula1, TimeSpan? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(formula1));
            string? f2 = formula2.HasValue ? InvariantNumberText.Get(ExcelDateSystemConverter.ToSerial(formula2.Value)) : null;
            ValidationAdd(a1Range, "time", @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a text length validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationTextLength(string a1Range, ExcelDataValidationOperator @operator, int formula1, int? formula2 = null, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            string f1 = formula1.ToString(System.Globalization.CultureInfo.InvariantCulture);
            string? f2 = formula2?.ToString(System.Globalization.CultureInfo.InvariantCulture);
            ValidationAdd(a1Range, "textLength", @operator, f1, f2, allowBlank, errorTitle, errorMessage);
        }

        /// <summary>
        /// Applies a custom formula validation to the specified A1 range.
        /// </summary>
        internal void CreateDataValidationCustomFormula(string a1Range, string formula, bool allowBlank = true, string? errorTitle = null, string? errorMessage = null) {
            if (string.IsNullOrWhiteSpace(formula)) throw new ArgumentNullException(nameof(formula));
            ValidationAdd(a1Range, "custom", null, formula, null, allowBlank, errorTitle, errorMessage);
        }

        private void ValidationAdd(string a1Range, string type, ExcelDataValidationOperator? @operator, string formula1, string? formula2, bool allowBlank, string? errorTitle, string? errorMessage) {
            if (string.IsNullOrWhiteSpace(a1Range)) throw new ArgumentNullException(nameof(a1Range));
            if (string.IsNullOrWhiteSpace(formula1)) throw new ArgumentNullException(nameof(formula1));
            if (formula1.Length > MaximumDataValidationFormulaLength) {
                throw new ArgumentException(
                    $"The validation formula exceeds Excel's {MaximumDataValidationFormulaLength}-character limit.",
                    nameof(formula1));
            }
            if (formula2 != null && formula2.Length > MaximumDataValidationFormulaLength) {
                throw new ArgumentException(
                    $"The validation formula exceeds Excel's {MaximumDataValidationFormulaLength}-character limit.",
                    nameof(formula2));
            }

            bool requiresTwo = @operator == ExcelDataValidationOperator.Between || @operator == ExcelDataValidationOperator.NotBetween;
            if (requiresTwo && formula2 == null) throw new ArgumentNullException(nameof(formula2));

            AppendStandardDataValidation(a1Range, type, @operator, formula1, formula2, allowBlank, errorTitle, errorMessage);
        }

        private void AppendStandardDataValidation(string range, string type, ExcelDataValidationOperator? @operator,
            string formula1, string? formula2, bool allowBlank, string? errorTitle, string? errorMessage) {
            AppendDataValidation(validations => {
                OfficeXmlNode validation = validations.CreateElement(ValidationNamespace, "dataValidation");
                validation.SetAttribute("type", type);
                validation.SetBooleanAttribute("allowBlank", allowBlank);
                if (@operator.HasValue) validation.SetAttribute("operator", @operator.Value.ToOpenXmlToken());
                validation.SetAttribute("sqref", range);
                if (!string.IsNullOrEmpty(errorTitle) || !string.IsNullOrEmpty(errorMessage)) {
                    validation.SetBooleanAttribute("showErrorMessage", true);
                    validation.SetAttribute("errorTitle", errorTitle ?? string.Empty);
                    validation.SetAttribute("error", errorMessage ?? string.Empty);
                }

                validation.Append(validation.CreateElement(ValidationNamespace, "formula1")).SetInnerText(formula1);
                if (formula2 != null) validation.Append(validation.CreateElement(ValidationNamespace, "formula2")).SetInnerText(formula2);
                return validation;
            });
        }

        private void AppendDataValidation(Func<OfficeXmlNode, OfficeXmlNode> create) {
            using var preserveDirectDataSet = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
            WriteLockWorksheetPreparationOnly(() => {
                OfficeXmlNode worksheet = WorksheetGridRoot;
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

        internal void AppendLegacyDataValidation(DataValidation dataValidation) =>
            AppendDataValidation(_ => OfficeXmlNode.FromSdk(dataValidation));

        private static uint CountDataValidations(OfficeXmlNode container) {
            uint count = 0U;
            foreach (OfficeXmlNode _ in container.Children(ValidationNamespace, "dataValidation")) count++;
            return count;
        }

        private static string BuildInlineValidationListFormula(IEnumerable<string> items) {
            var builder = new StringBuilder(MaximumDataValidationFormulaLength);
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
                    if (builder.Length >= MaximumDataValidationFormulaLength) ThrowInlineListTooLong();
                }
                if (builder.Length >= MaximumDataValidationFormulaLength) ThrowInlineListTooLong();
            }
            builder.Append('"');
            if (builder.Length > MaximumDataValidationFormulaLength) ThrowInlineListTooLong();
            return builder.ToString();
        }

        private static void ThrowInlineListTooLong() => throw new ArgumentException(
            $"The inline validation list exceeds Excel's {MaximumDataValidationFormulaLength}-character formula limit.",
            "items");

        private static void InsertDataValidations(OfficeXmlNode worksheet, OfficeXmlNode validations) {
            OfficeXmlNode tableParts = worksheet.Child(ValidationNamespace, "tableParts");
            if (tableParts.Exists) {
                worksheet.InsertBefore(validations, tableParts);
                return;
            }

            OfficeXmlNode preceding = default;
            foreach (OfficeXmlNode conditional in worksheet.Children(ValidationNamespace, "conditionalFormatting")) preceding = conditional;
            if (preceding.IsNone) preceding = worksheet.Child(ValidationNamespace, "autoFilter");
            if (preceding.IsNone) preceding = worksheet.Child(ValidationNamespace, "sheetData");
            OfficeXmlNode last = worksheet.LastChild;
            worksheet.InsertBefore(validations, preceding.Exists ? preceding.NextSibling
                : last.Is(ValidationNamespace, "extLst") ? last : default);
        }
    }
}
