using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using X14 = DocumentFormat.OpenXml.Office2010.Excel;
using Xm = DocumentFormat.OpenXml.Office.Excel;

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
                OpenXmlElement backing = RequireAttachedConditionalFormattingRule(rule);
                WorkbookPart workbook = _excelDocument.WorkbookPartRoot;
                ExcelStyleColor? font = color.HasValue ? ExcelStyleColor.From(color.Value, _excelDocument.ColorTheme) : null;
                ExcelStyleColor? fill = fillColor.HasValue ? ExcelStyleColor.From(fillColor.Value, _excelDocument.ColorTheme) : null;
                if (backing is ConditionalFormattingRule standard) {
                    standard.FormatId = _excelDocument.EditWorkbookStyles(styles =>
                        styles.EditDifferentialFormat(standard.FormatId?.Value, candidate => ApplyConditionalColors(candidate, font, fill)));
                    string range = (standard.Parent as ConditionalFormatting)?.SequenceOfReferences?.InnerText ?? rule.Range;
                    updated = ReadConditionalFormattingInfo(standard, range, workbook.WorkbookStylesPart?.Stylesheet, workbook);
                } else if (backing is X14.ConditionalFormattingRule extension) {
                    X14.DifferentialType differential = extension.GetFirstChild<X14.DifferentialType>() ?? new X14.DifferentialType();
                    ApplyConditionalColors(OfficeXmlNode.FromSdk(differential), font, fill);
                    if (differential.Parent == null) InsertBeforeRuleExtension(extension, differential);
                    string range = extension.Parent?.GetFirstChild<Xm.ReferenceSequence>()?.Text ?? rule.Range;
                    updated = ReadOffice2010ConditionalFormattingInfo(extension, range, workbook);
                } else {
                    throw new InvalidOperationException("The conditional-formatting rule type is unsupported.");
                }
            });
            return updated!;
        }

        private static void ApplyConditionalColors(OfficeXmlNode differential, ExcelStyleColor? fontColor, ExcelStyleColor? fillColor) {
            if (fontColor is { } text) {
                OfficeXmlNode font = differential.Child(ConditionalStylesNamespace, "font");
                if (font.IsNone) font = InsertDifferentialStyleChild(differential, differential.CreateElement(ConditionalStylesNamespace, "font"));
                font.RemoveChildren(ConditionalStylesNamespace, "color");
                OfficeXmlNode color = font.CreateElement(ConditionalStylesNamespace, "color");
                color.SetAttribute(text.Attribute, text.Value);
                OfficeXmlNode reference = font.Children().ToList().FirstOrDefault(child => child.NamespaceId == ConditionalStylesNamespace
                    && child.LocalName is "name" or "family" or "charset" or "scheme");
                font.InsertBefore(color, reference);
            }
            if (fillColor is { } background) {
                differential.Child(ConditionalStylesNamespace, "fill").Remove();
                AddConditionalFill(differential, background);
            }
        }
    }
}
