namespace OfficeIMO.Excel {
    public sealed partial class ExcelCellStyleInfo {
        /// <summary>Copies resolved visual metadata while replacing its immutable border snapshot.</summary>
        internal ExcelCellStyleInfo CopyWithBorder(ExcelCellBorderInfo? border) {
            var copy = (ExcelCellStyleInfo)MemberwiseClone();
            copy.Border = border;
            return copy;
        }

        /// <summary>Copies the style with the font of a run of the cell's text, which leaves the rest to the cell.</summary>
        internal ExcelCellStyleInfo CopyWithRun(ExcelRichTextRun run) {
            var copy = (ExcelCellStyleInfo)MemberwiseClone();
            if (run.BoldSpecified) {
                copy.Bold = run.Bold;
                copy.IsExplicitlyNotBold = !run.Bold;
            }
            if (run.ItalicSpecified) copy.Italic = run.Italic;
            if (run.UnderlineSpecified) {
                copy.Underline = run.Underline;
                copy.UnderlineStyle = run.UnderlineStyle;
            }
            if (run.StrikethroughSpecified) copy.Strikethrough = run.Strikethrough;
            if (run.Baseline.HasValue) copy.Baseline = run.Baseline;
            if (!string.IsNullOrWhiteSpace(run.FontFamily)) copy.FontFamily = run.FontFamily;
            if (run.FontSize.HasValue) copy.FontSize = run.FontSize;
            if (run.Color is OfficeColor color) {
                copy.FontColorArgb = color.ToArgbHex();
                copy.OverridesTableFontColor = true;
            }
            return copy;
        }

        /// <summary>Copies the style with the number format of a conditional rule.</summary>
        internal ExcelCellStyleInfo CopyWithNumberFormat(uint numberFormatId, string numberFormatCode) {
            var copy = (ExcelCellStyleInfo)MemberwiseClone();
            copy.NumberFormatId = numberFormatId;
            copy.NumberFormatCode = numberFormatCode;
            return copy;
        }
    }
}
