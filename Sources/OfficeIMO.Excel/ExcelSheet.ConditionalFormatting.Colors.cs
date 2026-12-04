using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Sets supplied text and solid-fill colors on an attached conditional rule, preserving its other native styling.
        /// Returns a fresh editable snapshot. If both colors are omitted, applies the creation theme's Danger text and light Danger fill.
        /// When one color is supplied, the other remains unchanged. Native theme roles stay linked to the workbook.
        /// </summary>
        public ExcelConditionalFormattingInfo SetConditionalFormattingColors(ExcelConditionalFormattingInfo rule,
            OfficeColor? color = null, OfficeColor? fillColor = null) {
            ArgumentNullException.ThrowIfNull(rule);
            if (!color.HasValue && !fillColor.HasValue) {
                color = OfficeColor.Danger;
                fillColor = _excelDocument.EffectiveCreationTheme.Surfaces.DangerFill;
            }
            ExcelConditionalFormattingInfo? updated = null;
            using var preserveDirectDataSet = _excelDocument.PreserveDirectDataSetSaveCandidateDuringDirtyMarks();
            WriteLock(() => {
                OfficeXmlNode backing = RequireAttachedConditionalFormattingRule(rule);
                ExcelStyleColor? font = color.HasValue ? ExcelStyleColor.From(color.Value, _excelDocument.ColorTheme) : null;
                ExcelStyleColor? fill = fillColor.HasValue ? ExcelStyleColor.From(fillColor.Value, _excelDocument.ColorTheme) : null;
                string range;
                if (backing.Is(WorksheetMarkup, "cfRule")) {
                    uint? differential = _excelDocument.EditConditionalDifferentialFormat(backing.UInt32Attribute("dxfId"),
                        candidate => ApplyConditionalColors(candidate, font, fill));
                    backing.SetUInt32Attribute("dxfId", differential);
                    range = backing.Parent.Attribute("sqref") ?? rule.Range;
                } else if (backing.Is(Spreadsheet2010Namespace, "cfRule")) {
                    OfficeXmlNode differential = backing.Child(Spreadsheet2010Namespace, "dxf");
                    if (differential.IsNone) {
                        OfficeXmlNode before = backing.Children().ToList().FirstOrDefault(child => child.LocalName == "extLst");
                        differential = backing.InsertBefore(backing.CreateElement(Spreadsheet2010Namespace, "dxf", "x14"), before);
                    }
                    ApplyConditionalColors(differential, font, fill);
                    OfficeXmlNode references = backing.Parent.Child(ExcelFormulaNamespace, "sqref");
                    range = references.Exists ? references.InnerText : rule.Range;
                } else {
                    throw new InvalidOperationException("The conditional-formatting rule type is unsupported.");
                }
                updated = ReadConditionalRuleMarkup(backing, range);
            });
            return updated!;
        }

        private static void ApplyConditionalColors(OfficeXmlNode differential, ExcelStyleColor? fontColor, ExcelStyleColor? fillColor) {
            if (fontColor is { } text) {
                OfficeXmlNode font = ExcelStylesheet.StyleCollection(differential, "font");
                if (font.IsNone) font = InsertDifferentialStyleChild(differential, differential.CreateElement(ConditionalStylesNamespace, "font"));
                ExcelStylesheet.SetFontColor(font, text);
            }
            if (fillColor is { } background) {
                ExcelStylesheet.StyleCollection(differential, "fill").Remove();
                AddConditionalFill(differential, background);
            }
        }
    }
}
