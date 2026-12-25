using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    internal static class LegacyXlsDataValidationProjector {
        internal static void Project(LegacyXlsWorkbook workbook, ExcelSheet sheet, LegacyXlsDataValidation validation) {
            switch (validation.Type) {
                case LegacyXlsDataValidationType.None:
                    ProjectAnyValue(sheet, validation);
                    break;
                case LegacyXlsDataValidationType.WholeNumber:
                    ProjectWholeNumber(sheet, validation);
                    break;
                case LegacyXlsDataValidationType.Decimal:
                    ProjectDecimal(sheet, validation);
                    break;
                case LegacyXlsDataValidationType.List:
                    ProjectList(sheet, validation);
                    break;
                case LegacyXlsDataValidationType.Date:
                    ProjectDate(sheet, validation);
                    break;
                case LegacyXlsDataValidationType.Time:
                    ProjectTime(sheet, validation);
                    break;
                case LegacyXlsDataValidationType.TextLength:
                    ProjectTextLength(sheet, validation);
                    break;
                case LegacyXlsDataValidationType.Custom:
                    ProjectCustom(sheet, validation);
                    break;
            }
        }

        private static void ProjectWholeNumber(ExcelSheet sheet, LegacyXlsDataValidation validation) {
            ProjectFormulaBackedValidation(sheet, validation, "whole");
        }

        private static void ProjectDecimal(ExcelSheet sheet, LegacyXlsDataValidation validation) {
            ProjectFormulaBackedValidation(sheet, validation, "decimal");
        }

        private static void ProjectList(ExcelSheet sheet, LegacyXlsDataValidation validation) {
            if (validation.ListItems.Count == 0
                && string.IsNullOrWhiteSpace(validation.ListSourceRange)
                && string.IsNullOrWhiteSpace(validation.ListSourceName)) {
                return;
            }

            string range = ToRange(validation);
            string formula;
            if (validation.ListItems.Count > 0) {
                formula = "\"" + string.Join(",", validation.ListItems.Select(item => item.Replace("\"", "\"\""))) + "\"";
            } else if (!string.IsNullOrWhiteSpace(validation.ListSourceRange)) {
                string sourceRange = validation.ListSourceRange!.Trim();
                if (sourceRange.StartsWith("=", StringComparison.Ordinal)) {
                    sourceRange = sourceRange.Substring(1).Trim();
                }

                if (!string.IsNullOrWhiteSpace(validation.ListSourceSheetName)) {
                    sourceRange = ExcelChartUtils.EnsureSheetQualifiedRange(validation.ListSourceSheetName!.Trim(), sourceRange);
                }

                formula = "=" + sourceRange;
            } else {
                string sourceName = validation.ListSourceName!.Trim();
                formula = sourceName.StartsWith("=", StringComparison.Ordinal) ? sourceName : "=" + sourceName;
            }

            AppendValidation(sheet, validation, range, "list", null, formula);
        }

        private static void ProjectDate(ExcelSheet sheet, LegacyXlsDataValidation validation) {
            ProjectFormulaBackedValidation(
                sheet,
                validation,
                "date",
                validation.Formula1,
                validation.Formula2);
        }

        private static void ProjectTime(ExcelSheet sheet, LegacyXlsDataValidation validation) {
            ProjectFormulaBackedValidation(sheet, validation, "time");
        }

        private static void ProjectTextLength(ExcelSheet sheet, LegacyXlsDataValidation validation) {
            ProjectFormulaBackedValidation(sheet, validation, "textLength");
        }

        private static void ProjectCustom(ExcelSheet sheet, LegacyXlsDataValidation validation) {
            if (string.IsNullOrWhiteSpace(validation.Formula1)) {
                return;
            }

            string range = ToRange(validation);
            AppendValidation(sheet, validation, range, "custom", null, validation.Formula1);
        }

        private static void ProjectAnyValue(ExcelSheet sheet, LegacyXlsDataValidation validation) {
            string range = ToRange(validation);
            AppendValidation(sheet, validation, range, "none", null, null);
        }

        private static void ProjectFormulaBackedValidation(
            ExcelSheet sheet,
            LegacyXlsDataValidation validation,
            string type,
            string? formula1 = null,
            string? formula2 = null) {
            formula1 ??= validation.Formula1;
            formula2 ??= validation.Formula2;
            if (string.IsNullOrWhiteSpace(formula1)) {
                return;
            }

            string range = ToRange(validation);
            AppendValidation(sheet, validation, range, type, ToDataValidationOperator(validation.Operator), formula1, formula2);
        }

        private static void AppendValidation(
            ExcelSheet sheet,
            LegacyXlsDataValidation validation,
            string range,
            string type,
            string? @operator,
            string? formula1,
            string? formula2 = null) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            sheet.AppendDataValidation(parent => {
                OfficeXmlNode node = parent.CreateElement(ns, "dataValidation");
                node.SetAttribute("type", type);
                node.SetBooleanAttribute("allowBlank", validation.AllowBlank);
                node.SetAttribute("operator", @operator);
                node.SetAttribute("sqref", range);

                if (validation.ShowInputMessage
                    && (!string.IsNullOrWhiteSpace(validation.PromptTitle) || !string.IsNullOrWhiteSpace(validation.Prompt))) {
                    node.SetBooleanAttribute("showInputMessage", true);
                    node.SetAttribute("promptTitle", ExcelSheet.WriteDataValidationText(validation.PromptTitle));
                    node.SetAttribute("prompt", ExcelSheet.WriteDataValidationText(validation.Prompt));
                }
                if (validation.ShowErrorMessage
                    && (!string.IsNullOrWhiteSpace(validation.ErrorTitle) || !string.IsNullOrWhiteSpace(validation.Error))) {
                    node.SetBooleanAttribute("showErrorMessage", true);
                    node.SetAttribute("errorTitle", ExcelSheet.WriteDataValidationText(validation.ErrorTitle));
                    node.SetAttribute("error", ExcelSheet.WriteDataValidationText(validation.Error));
                }

                node.SetBooleanAttribute("showInputMessage", validation.ShowInputMessage);
                node.SetBooleanAttribute("showErrorMessage", validation.ShowErrorMessage);
                node.SetAttribute("promptTitle", ExcelSheet.WriteDataValidationText(validation.PromptTitle));
                node.SetAttribute("prompt", ExcelSheet.WriteDataValidationText(validation.Prompt));
                node.SetAttribute("errorTitle", ExcelSheet.WriteDataValidationText(validation.ErrorTitle));
                node.SetAttribute("error", ExcelSheet.WriteDataValidationText(validation.Error));
                if (validation.ErrorStyle != LegacyXlsDataValidationErrorStyle.Stop) {
                    node.SetAttribute("errorStyle", ToDataValidationErrorStyle(validation.ErrorStyle));
                }
                if (validation.SuppressDropDown) node.SetBooleanAttribute("showDropDown", true);

                if (formula1 != null) node.Append(node.CreateElement(ns, "formula1")).SetInnerText(formula1);
                if (!string.IsNullOrWhiteSpace(formula2)) node.Append(node.CreateElement(ns, "formula2")).SetInnerText(formula2!);
                return node;
            });
        }

        private static string ToRange(LegacyXlsDataValidation validation) {
            return string.Join(" ", validation.Ranges);
        }

        private static string ToDataValidationOperator(LegacyXlsDataValidationOperator @operator) {
            return @operator switch {
                LegacyXlsDataValidationOperator.Between => "between",
                LegacyXlsDataValidationOperator.NotBetween => "notBetween",
                LegacyXlsDataValidationOperator.Equal => "equal",
                LegacyXlsDataValidationOperator.NotEqual => "notEqual",
                LegacyXlsDataValidationOperator.GreaterThan => "greaterThan",
                LegacyXlsDataValidationOperator.LessThan => "lessThan",
                LegacyXlsDataValidationOperator.GreaterThanOrEqual => "greaterThanOrEqual",
                _ => "lessThanOrEqual"
            };
        }

        private static string ToDataValidationErrorStyle(LegacyXlsDataValidationErrorStyle errorStyle) {
            return errorStyle switch {
                LegacyXlsDataValidationErrorStyle.Warning => "warning",
                LegacyXlsDataValidationErrorStyle.Information => "information",
                _ => "stop"
            };
        }
    }
}
