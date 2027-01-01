using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Gets the worksheet default row height as a physical dimension, or null when the sheet uses the application default.
        /// </summary>
        public OfficeLength? DefaultRowHeight => ReadSheetFormat(format =>
            ReadLayoutDouble(format, "defaultRowHeight") is double height ? OfficeLength.Points(height) : (OfficeLength?)null);

        /// <summary>Whether the sheet states a default row height that was chosen by hand.</summary>
        internal bool HasCustomDefaultRowHeight => ReadSheetFormat(format =>
            ReadLayoutBoolean(format, "customHeight") && ReadLayoutDouble(format, "defaultRowHeight") > 0D);

        /// <summary>
        /// Gets whether empty worksheet rows are hidden by default.
        /// </summary>
        public bool DefaultRowsHidden => ReadSheetFormat(format => ReadLayoutBoolean(format, "zeroHeight"));

        /// <summary>
        /// Gets the worksheet default column width in character units, or null when the sheet uses the application default.
        /// </summary>
        public ExcelColumnWidth? DefaultColumnWidth => ReadSheetFormat(format =>
            ReadLayoutDouble(format, "defaultColWidth") is double width ? ExcelColumnWidth.Characters(width) : (ExcelColumnWidth?)null);

        /// <summary>Gets the unpadded base column width used when no default width is authored.</summary>
        internal void SetImportedBaseColumnWidth(uint width) {
            if (width > 255) throw new InvalidDataException("Invalid imported base column width.");
            WriteLockConditional(() => ChangeDefaultColumnWidth(() => GetOrCreateSheetFormatProperties().SetUInt32Attribute("baseColWidth", width)));
        }

        internal double BaseColumnWidth => ReadSheetFormat(format => ReadLayoutUInt32(format, "baseColWidth") ?? 8U);

        /// <summary>The height in points of a row with one line in the workbook font.</summary>
        internal double GetWorkbookFontRowHeight() {
            OfficeFontInfo? font = _excelDocument.GetWorkbookDefaultFontInfo();
            return ReadSheetFormat(format => Utilities.ExcelDefaultCellSizes.GetLineHeightPoints(format, font));
        }

        private T ReadSheetFormat<T>(Func<OfficeXmlNode, T> read) => _excelDocument.ReadWorksheetGridMarkup(this,
            worksheet => read(worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetFormatPr")));

        /// <summary>
        /// Sets the worksheet default row height.
        /// </summary>
        /// <param name="height">Default row height. Excel supports physical heights up to 409 points.</param>
        /// <param name="hidden">Whether empty rows should be hidden by default.</param>
        /// <param name="save">Whether to save the worksheet XML immediately.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetDefaultRowHeight(OfficeLength height, bool hidden = false, bool save = true) =>
            SetDefaultRowHeightCore(ExcelColumnWidth.Length(height).ToRowPoints(this), hidden, save, roundToHundredths: true);

        /// <summary>Retains native imported height zero independently of the hidden default.</summary>
        internal void SetDefaultRowHeightExact(double height, bool hidden = false, bool save = true) {
            if (height != 0d) {
                SetDefaultRowHeightCore(height, hidden, save, roundToHundredths: false);
                return;
            }
            WriteLock(() => {
                OfficeXmlNode sheetFormat = GetOrCreateSheetFormatProperties();
                sheetFormat.SetDoubleAttribute("defaultRowHeight", 0d);
                sheetFormat.SetBooleanAttribute("customHeight", true);
                sheetFormat.SetBooleanAttribute("zeroHeight", hidden);
                if (save) ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
            });
        }

        private void SetDefaultRowHeightCore(double height, bool hidden, bool save,
            bool roundToHundredths) {
            if (double.IsNaN(height) || double.IsInfinity(height) || height <= 0D || height > 409D) {
                throw new ArgumentOutOfRangeException(nameof(height), "Default row height must be greater than 0 and less than or equal to 409 points.");
            }

            WriteLock(() => {
                OfficeXmlNode sheetFormat = GetOrCreateSheetFormatProperties();
                sheetFormat.SetDoubleAttribute("defaultRowHeight", roundToHundredths ? OfficeRounding.Round(height, 2) : height);
                sheetFormat.SetBooleanAttribute("customHeight", true);
                sheetFormat.SetBooleanAttribute("zeroHeight", hidden);
                if (save) {
                    ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                }
            });
        }

        /// <summary>
        /// Sets the worksheet default column width from characters or a physical length.
        /// </summary>
        /// <param name="width">Default column width. Excel supports resolved widths up to 255 character units.</param>
        /// <param name="save">Whether to save the worksheet XML immediately.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetDefaultColumnWidth(ExcelColumnWidth width, bool save = true) =>
            SetDefaultColumnWidthCore(width.ToCharacters(this), save, roundToHundredths: true);

        internal void SetDefaultColumnWidthExact(double width, bool save = true) =>
            SetDefaultColumnWidthCore(width, save, roundToHundredths: false);

        private void SetDefaultColumnWidthCore(double width, bool save,
            bool roundToHundredths) {
            if (double.IsNaN(width) || double.IsInfinity(width) || width <= 0D || width > 255D) {
                throw new ArgumentOutOfRangeException(nameof(width), "Default column width must be greater than 0 and less than or equal to 255 character units.");
            }

            WriteLock(() => {
                ChangeDefaultColumnWidth(() => {
                    OfficeXmlNode sheetFormat = GetOrCreateSheetFormatProperties();
                    sheetFormat.SetDoubleAttribute("defaultColWidth", roundToHundredths ? OfficeRounding.Round(width, 2) : width);
                });
                if (save) {
                    ExcelPartRef.WorksheetForMetadata(this).SaveRoot();
                }
            });
        }

        private OfficeXmlNode GetOrCreateSheetFormatProperties() {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode sheetFormat = worksheet.Child(spreadsheet, "sheetFormatPr");
            if (sheetFormat.Exists) return sheetFormat;

            OfficeXmlNode before = worksheet.Child(spreadsheet, "cols");
            if (before.IsNone) before = worksheet.Child(spreadsheet, "sheetData");
            if (before.IsNone) before = worksheet.Child(spreadsheet, "extLst");
            sheetFormat = worksheet.CreateElement(spreadsheet, "sheetFormatPr");
            sheetFormat.SetDoubleAttribute("defaultRowHeight", 15D);
            return worksheet.InsertBefore(sheetFormat, before);
        }
    }
}
