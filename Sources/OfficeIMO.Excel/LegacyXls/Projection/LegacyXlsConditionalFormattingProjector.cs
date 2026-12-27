using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Projection {
    internal static class LegacyXlsConditionalFormattingProjector {
        internal static void Project(ExcelSheet sheet, LegacyXlsConditionalFormatting conditionalFormatting) {
            string range = string.Join(" ", conditionalFormatting.Ranges);
            if (string.IsNullOrWhiteSpace(range) || string.IsNullOrWhiteSpace(conditionalFormatting.Formula1)) {
                return;
            }

            uint? differentialFormatId = TryAppendDifferentialFormat(sheet, conditionalFormatting.DifferentialFormat);
            switch (conditionalFormatting.Type) {
                case LegacyXlsConditionalFormattingType.CellIs:
                    if (!conditionalFormatting.Operator.HasValue) {
                        return;
                    }

                    ExcelConditionalFormat comparison = sheet.CreateConditionalCellIsRule(
                        range,
                        ToOperator(conditionalFormatting.Operator.Value),
                        conditionalFormatting.Formula1,
                        conditionalFormatting.Formula2,
                        fillColor: null,
                        conditionalFormatting.StopIfTrue,
                        conditionalFormatting.Priority);
                    ApplyDifferentialFormatId(sheet, differentialFormatId, range, comparison.Priority, ExcelConditionalFormatType.CellIs);
                    break;
                case LegacyXlsConditionalFormattingType.Formula:
                    ExcelConditionalFormat expression = sheet.CreateConditionalFormulaRule(range, conditionalFormatting.Formula1, fillColor: null, conditionalFormatting.StopIfTrue, conditionalFormatting.Priority);
                    ApplyDifferentialFormatId(sheet, differentialFormatId, range, expression.Priority, ExcelConditionalFormatType.Expression);
                    break;
            }
        }

        private static void ApplyDifferentialFormatId(ExcelSheet sheet, uint? differentialFormatId, string range, int priority, ExcelConditionalFormatType type) {
            if (differentialFormatId.HasValue) {
                sheet.SetConditionalFormattingRuleDifferentialFormatId(range, priority, type, differentialFormatId.Value);
            }
        }

        private static uint? TryAppendDifferentialFormat(ExcelSheet sheet, LegacyXlsDifferentialFormat? differentialFormat) {
            if (differentialFormat == null) {
                return null;
            }

            OfficeXmlNode format = OfficeXmlNode.None.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "dxf");
            if (!string.IsNullOrWhiteSpace(differentialFormat.FontColor)
                || differentialFormat.FontBold.HasValue || differentialFormat.FontItalic.HasValue
                || differentialFormat.FontStrikethrough.HasValue || differentialFormat.FontUnderline.HasValue) {
                OfficeXmlNode font = Add(format, "font");
                if (!string.IsNullOrWhiteSpace(differentialFormat.FontColor)) Add(font, "color").SetAttribute("rgb", differentialFormat.FontColor);
                AddToggle(font, "b", differentialFormat.FontBold);
                AddToggle(font, "i", differentialFormat.FontItalic);
                AddToggle(font, "strike", differentialFormat.FontStrikethrough);
                if (differentialFormat.FontUnderline is byte underline) {
                    Add(font, "u").SetAttribute("val", underline switch {
                        0 => "none",
                        2 => "double",
                        0x21 => "singleAccounting",
                        0x22 => "doubleAccounting",
                        _ => "single"
                    });
                }
            }

            if (!string.IsNullOrWhiteSpace(differentialFormat.NumberFormatCode)) {
                OfficeXmlNode numberFormat = Add(format, "numFmt");
                numberFormat.SetUInt32Attribute("numFmtId", differentialFormat.NumberFormatId ?? 164U);
                numberFormat.SetAttribute("formatCode", differentialFormat.NumberFormatCode);
            }

            string? color = differentialFormat.FillForegroundColor ?? differentialFormat.FillBackgroundColor;
            if (!string.IsNullOrWhiteSpace(color)) {
                OfficeXmlNode pattern = Add(Add(format, "fill"), "patternFill");
                pattern.SetAttribute("patternType", Pattern(differentialFormat.FillPattern));
                Add(pattern, "fgColor").SetAttribute("rgb", color);
                Add(pattern, "bgColor").SetAttribute("rgb", differentialFormat.FillBackgroundColor ?? color);
            }

            if (differentialFormat.Border is { HasAnySide: true } border) {
                OfficeXmlNode markup = Add(format, "border");
                AddBorderSide(markup, "left", border.Left);
                AddBorderSide(markup, "right", border.Right);
                AddBorderSide(markup, "top", border.Top);
                AddBorderSide(markup, "bottom", border.Bottom);
            }

            return format.FirstChild.Exists ? sheet.AppendConditionalDifferentialFormat(format) : null;
        }

        private static OfficeXmlNode Add(OfficeXmlNode parent, string name) => ExcelStylesheet.AddStyleElement(parent, name);

        /// <summary>Adds a font setting the rule turns on or off; one it leaves unchanged has no element.</summary>
        private static void AddToggle(OfficeXmlNode font, string name, bool? value) {
            if (value.HasValue) Add(font, name).SetAttribute("val", value.Value ? null : "0");
        }

        private static void AddBorderSide(OfficeXmlNode parent, string name, LegacyXlsDifferentialBorderSide? side) {
            if (side == null) return;
            OfficeXmlNode element = Add(parent, name);
            string? style = side.Style == 0 ? "none" : side.Style < 14 ? ((ExcelBorderStyle)side.Style).ToOpenXmlToken() : null;
            element.SetAttribute("style", style);
            if (!string.IsNullOrWhiteSpace(side.Color)) Add(element, "color").SetAttribute("rgb", side.Color);
        }

        private static string Pattern(byte? pattern) => pattern switch {
            2 => "mediumGray",
            3 => "darkGray",
            4 => "lightGray",
            5 => "darkHorizontal",
            6 => "darkVertical",
            7 => "darkDown",
            8 => "darkUp",
            9 => "darkGrid",
            10 => "darkTrellis",
            11 => "lightHorizontal",
            12 => "lightVertical",
            13 => "lightDown",
            14 => "lightUp",
            15 => "lightGrid",
            16 => "lightTrellis",
            17 => "gray125",
            18 => "gray0625",
            _ => "solid"
        };

        private static ExcelConditionalFormattingOperator ToOperator(LegacyXlsConditionalFormattingOperator @operator) {
            return @operator switch {
                LegacyXlsConditionalFormattingOperator.Between => ExcelConditionalFormattingOperator.Between,
                LegacyXlsConditionalFormattingOperator.NotBetween => ExcelConditionalFormattingOperator.NotBetween,
                LegacyXlsConditionalFormattingOperator.Equal => ExcelConditionalFormattingOperator.Equal,
                LegacyXlsConditionalFormattingOperator.NotEqual => ExcelConditionalFormattingOperator.NotEqual,
                LegacyXlsConditionalFormattingOperator.GreaterThan => ExcelConditionalFormattingOperator.GreaterThan,
                LegacyXlsConditionalFormattingOperator.LessThan => ExcelConditionalFormattingOperator.LessThan,
                LegacyXlsConditionalFormattingOperator.GreaterThanOrEqual => ExcelConditionalFormattingOperator.GreaterThanOrEqual,
                _ => ExcelConditionalFormattingOperator.LessThanOrEqual
            };
        }
    }
}
