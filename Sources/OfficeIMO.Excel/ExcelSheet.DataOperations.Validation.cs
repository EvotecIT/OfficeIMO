using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Maximum character count supported by an Excel data-validation formula. A typed list may have 4,095.</summary>
        public const int MaxDataValidationFormulaLength = 255;

        /// <summary>The most characters of a typed list, with its commas. Excel refuses an .xlsx file with a longer one and ignores it in .xlsb.</summary>
        internal const int MaxValidationListLength = 4095;

        private const int ValidationNamespace = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>
        /// Applies a list validation to the specified A1 range using explicit items.
        /// </summary>
        internal void CreateDataValidationList(string a1Range, IEnumerable<string> items, bool allowBlank = true) {
            if (string.IsNullOrWhiteSpace(a1Range)) throw new ArgumentNullException(nameof(a1Range));
            ArgumentNullException.ThrowIfNull(items);

            string formula = BuildInlineValidationListFormula(items);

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
        /// A range without any <c>$</c> becomes absolute; other sources stay as written.
        /// </summary>
        internal void CreateDataValidationListRange(string a1Range, string sourceA1Range, string? sourceSheetName = null, bool allowBlank = true) {
            if (string.IsNullOrWhiteSpace(a1Range)) throw new ArgumentNullException(nameof(a1Range));
            if (string.IsNullOrWhiteSpace(sourceA1Range)) throw new ArgumentNullException(nameof(sourceA1Range));

            var normalizedSourceRange = sourceA1Range.Trim();
            if (normalizedSourceRange.StartsWith("=", StringComparison.Ordinal)) {
                normalizedSourceRange = normalizedSourceRange.Substring(1).Trim();
            } else {
                normalizedSourceRange = MakeListRangeAbsolute(normalizedSourceRange);
            }

            EnsureOneListRange(normalizedSourceRange, nameof(sourceA1Range));

            string formulaRange;
            if (string.IsNullOrWhiteSpace(sourceSheetName)) {
                formulaRange = normalizedSourceRange;
            } else {
                var effectiveSheetName = sourceSheetName!.Trim();
                FindTopLevel(normalizedSourceRange, ',', out bool hasCall);
                formulaRange = hasCall
                    ? QualifyReferences(normalizedSourceRange, effectiveSheetName)
                    : ExcelChartUtils.EnsureSheetQualifiedRange(effectiveSheetName, normalizedSourceRange);
                if (hasCall && _excelDocument.Sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, effectiveSheetName, StringComparison.OrdinalIgnoreCase)) is { } source) {
                    formulaRange = _excelDocument.QualifySheetNames(formulaRange, source);
                }
            }
            var formula = "=" + formulaRange;
            if (formula.Length > MaxDataValidationFormulaLength) {
                throw new ArgumentException(
                    $"The validation source exceeds Excel's {MaxDataValidationFormulaLength}-character formula limit.",
                    nameof(sourceA1Range));
            }

            AppendStandardDataValidation(a1Range, ExcelDataValidationType.List, null, formula, null, allowBlank, null, null);
        }

        /// <summary>Fixes a plain range in place, because Excel moves relative references along with every cell of the rule.</summary>
        private static string MakeListRangeAbsolute(string source) {
            if (!ExcelFormulaReferenceRewriter.TryReadReferenceAt(source, 0, out ExcelFormulaReferenceCandidate? match)
                || match!.Length != source.Length || match.HasSpill) return source;
            ExcelReference range = match.Reference;
            if (range.Start.RowAbsolute || range.Start.ColumnAbsolute || range.End.RowAbsolute || range.End.ColumnAbsolute) return source;
            string start = Absolute(range.Start);
            return (range.IsQualified ? range.Qualifier + "!" : string.Empty) + start
                + (range.Kind == ExcelReferenceKind.Cell ? string.Empty : ":" + Absolute(range.End));

            string Absolute(ExcelReferencePoint point) =>
                (range.Kind == ExcelReferenceKind.WholeRow ? string.Empty : "$" + ExcelA1.ColumnIndexToLetters(point.Column))
                + (range.Kind == ExcelReferenceKind.WholeColumn ? string.Empty : "$" + InvariantNumberText.Get(point.Row));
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
            AppendDataValidationRule(new ExcelDataValidation {
                Range = range,
                Type = type,
                Operator = @operator,
                AllowBlank = allowBlank,
                ErrorTitle = string.IsNullOrEmpty(errorTitle) ? null : errorTitle,
                Error = string.IsNullOrEmpty(errorMessage) ? null : errorMessage,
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
            if (source != null && FindTopLevel(source, ',', out _)) {
                throw new ArgumentException("A validation list reads one range. Put the items next to each other, or pass them as a list.", parameterName);
            }
        }

        /// <summary>
        /// Finds an operator that joins references, which can be names too. One in quotes, a call, an array or a table reference
        /// does not. <paramref name="hasCall"/> tells whether the formula has parentheses, such as those of a function.
        /// </summary>
        private static bool FindTopLevel(string formula, char joiner, out bool hasCall) {
            bool found = hasCall = false;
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
                else if (current is '(' or '{') {
                    depth++;
                    hasCall |= current == '(';
                }
                else if (current is ')' or '}') depth--;
                else if (current == joiner && depth == 0) found = true;
            }
            return found;
        }

        private static string BuildInlineValidationListFormula(IEnumerable<string> items) {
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
                    if (builder.Length - 1 > MaxValidationListLength) ThrowInlineListTooLong();
                }
                if (builder.Length - 1 > MaxValidationListLength) ThrowInlineListTooLong();
            }
            builder.Append('"');
            return builder.ToString();
        }

        private static void ThrowInlineListTooLong() => throw new ArgumentException(
            $"The inline validation list exceeds Excel's limit of {MaxValidationListLength} characters, commas included. Put the choices in cells and use that range.",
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
