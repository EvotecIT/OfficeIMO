using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Adds a cell-value comparison rule; authored through <see cref="ExcelRangeConditionalFormattingBuilder.CellIs"/>.</summary>
        internal ExcelConditionalFormattingInfo CreateConditionalCellIsRule(string range, ExcelConditionalFormattingOperator @operator,
            string formula1, string? formula2, OfficeColor? fillColor, bool stopIfTrue, int? priority) =>
            AuthorStandardConditionalRule(range, ExcelConditionalFormatType.CellIs, priority, rule => {
                _excelDocument.EnsureWorkbookThemeAndStyles();
                rule.SetAttribute("operator", @operator.ToOpenXmlToken());
                rule.SetBooleanAttribute("stopIfTrue", stopIfTrue);
                AppendConditionalMarkup(rule, "formula").SetInnerText(formula1);
                if (formula2 != null) AppendConditionalMarkup(rule, "formula").SetInnerText(formula2);
                if (fillColor.HasValue) rule.SetUInt32Attribute("dxfId", GetOrCreateDifferentialFillFormatId(fillColor.Value));
            });

        internal ExcelConditionalFormattingInfo CreateConditionalColorScale(string range, OfficeColor startColor, OfficeColor endColor) =>
            CreateConditionalColorScaleCore(range, startColor, endColor);

        internal ExcelConditionalFormattingInfo CreateConditionalColorScale(string range, OfficeColor startColor, OfficeColor midColor, OfficeColor endColor) =>
            CreateConditionalColorScaleCore(range, startColor, midColor, endColor);

        private ExcelConditionalFormattingInfo CreateConditionalColorScaleCore(string range, params OfficeColor[] colors) =>
            AuthorStandardConditionalRule(range, ExcelConditionalFormatType.ColorScale, null, rule => {
                OfficeXmlNode scale = AppendConditionalMarkup(rule, "colorScale");
                AppendConditionalThreshold(scale, "min");
                if (colors.Length == 3) AppendConditionalThreshold(scale, "percentile", "50");
                AppendConditionalThreshold(scale, "max");
                foreach (OfficeColor color in colors) AppendConditionalColor(scale, color);
            });

        internal ExcelConditionalFormattingInfo CreateConditionalDataBar(string range, OfficeColor color) =>
            AuthorStandardConditionalRule(range, ExcelConditionalFormatType.DataBar, null, rule => {
                OfficeXmlNode dataBar = AppendConditionalMarkup(rule, "dataBar");
                dataBar.SetBooleanAttribute("showValue", true);
                AppendConditionalThreshold(dataBar, "min");
                AppendConditionalThreshold(dataBar, "max");
                AppendConditionalColor(dataBar, color);
            });

        /// <summary>
        /// Adds an icon set with optional explicit thresholds. Provide either percent thresholds (0..100) or number
        /// thresholds; the count must match the icon count for the selected icon set (3/4/5).
        /// </summary>
        internal ExcelConditionalFormattingInfo CreateConditionalIconSet(string range, ExcelIconSet iconSet, bool showValue,
            bool reverseIconOrder, double[]? percentThresholds, double[]? numberThresholds) =>
            AuthorStandardConditionalRule(range, ExcelConditionalFormatType.IconSet, null, rule => {
                OfficeXmlNode icons = AppendConditionalMarkup(rule, "iconSet");
                icons.SetAttribute("iconSet", iconSet.ToOpenXmlToken());
                icons.SetBooleanAttribute("showValue", showValue);
                icons.SetBooleanAttribute("reverse", reverseIconOrder);
                int count = ResolveIconSetThresholdCount(iconSet);
                if (numberThresholds?.Length == count) {
                    foreach (double threshold in numberThresholds) AppendConditionalThreshold(icons, "num", InvariantNumberText.Get(threshold));
                } else if (percentThresholds?.Length == count) {
                    foreach (double threshold in percentThresholds) AppendConditionalThreshold(icons, "percent", InvariantNumberText.Get(threshold));
                } else {
                    int[] defaults = count == 3 ? new[] { 0, 33, 67 } : count == 4 ? new[] { 0, 25, 50, 75 } : new[] { 0, 20, 40, 60, 80 };
                    foreach (int threshold in defaults) AppendConditionalThreshold(icons, "percent", InvariantNumberText.Get(threshold));
                }
            });

        private ExcelConditionalFormattingInfo AuthorStandardConditionalRule(string range, ExcelConditionalFormatType type, int? priority,
            Action<OfficeXmlNode> configure) {
            if (string.IsNullOrEmpty(range)) throw new ArgumentNullException(nameof(range));
            using var preserveDirectDataSet = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
            ExcelConditionalFormattingInfo? snapshot = null;
            WriteLockWorksheetPreparationOnly(() => {
                OfficeXmlNode worksheet = WorksheetMetadataRoot;
                OfficeXmlNode container = worksheet.CreateElement(WorksheetMarkup, "conditionalFormatting");
                container.SetAttribute("sqref", range);
                OfficeXmlNode rule = AppendConditionalMarkup(container, "cfRule");
                rule.SetAttribute("type", type.ToOpenXmlToken());
                rule.SetInt32Attribute("priority", priority ?? GetNextConditionalFormattingPriority());
                configure(rule);
                OfficeXmlNode attached = InsertConditionalFormattingMarkup(worksheet, container);
                snapshot = ReadConditionalRuleMarkup(attached.Child(WorksheetMarkup, "cfRule"), range);
            });
            return snapshot!;
        }

        private static OfficeXmlNode InsertConditionalFormattingMarkup(OfficeXmlNode worksheet, OfficeXmlNode formatting) {
            OfficeXmlNode before = worksheet.Child(WorksheetMarkup, "tableParts");
            if (before.IsNone) {
                OfficeXmlNode after = worksheet.Child(WorksheetMarkup, "autoFilter");
                if (after.IsNone) after = worksheet.Child(WorksheetMarkup, "sheetData");
                if (after.Exists) before = after.NextSibling;
            }
            return worksheet.InsertBefore(formatting, before);
        }

        private static OfficeXmlNode AppendConditionalMarkup(OfficeXmlNode parent, string name) =>
            parent.Append(parent.CreateElement(WorksheetMarkup, name));

        private static void AppendConditionalThreshold(OfficeXmlNode visual, string type, string? value = null) {
            OfficeXmlNode threshold = AppendConditionalMarkup(visual, "cfvo");
            threshold.SetAttribute("type", type);
            if (value != null) threshold.SetAttribute("val", value);
        }

        private void AppendConditionalColor(OfficeXmlNode visual, OfficeColor color) {
            ExcelStyleColor value = ExcelStyleColor.From(color, _excelDocument.ColorTheme);
            AppendConditionalMarkup(visual, "color").SetAttribute(value.Attribute, value.Value);
        }

        private static int ResolveIconSetThresholdCount(ExcelIconSet iconSet) {
            if (iconSet == ExcelIconSet.ThreeArrows ||
                iconSet == ExcelIconSet.ThreeArrowsGray ||
                iconSet == ExcelIconSet.ThreeFlags ||
                iconSet == ExcelIconSet.ThreeSigns ||
                iconSet == ExcelIconSet.ThreeSymbols ||
                iconSet == ExcelIconSet.ThreeSymbols2 ||
                iconSet == ExcelIconSet.ThreeTrafficLights1 ||
                iconSet == ExcelIconSet.ThreeTrafficLights2) {
                return 3;
            }

            if (iconSet == ExcelIconSet.FourArrows ||
                iconSet == ExcelIconSet.FourArrowsGray ||
                iconSet == ExcelIconSet.FourRating ||
                iconSet == ExcelIconSet.FourRedToBlack ||
                iconSet == ExcelIconSet.FourTrafficLights) {
                return 4;
            }

            return 5;
        }

    }
}
