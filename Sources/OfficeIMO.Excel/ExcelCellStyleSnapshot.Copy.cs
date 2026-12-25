namespace OfficeIMO.Excel {
    public sealed partial class ExcelCellStyleInfo {
        /// <summary>Copies resolved visual metadata while replacing its immutable border snapshot.</summary>
        internal ExcelCellStyleInfo CopyWithBorder(ExcelCellBorderInfo? border) {
            var copy = (ExcelCellStyleInfo)MemberwiseClone();
            copy.Border = border;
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
