using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A chart sheet: a workbook sheet that holds one chart filling the sheet instead of cells.
    /// </summary>
    /// <remarks>
    /// The sheet is found again through its workbook sheet id on every use, so it stays usable after saves and renames.
    /// Create one with <see cref="ExcelChartOptions.ChartSheetName"/> and list them with <see cref="ExcelDocument.ChartSheets"/>.
    /// </remarks>
    public sealed class ExcelChartSheet {
        private readonly uint _sheetId;

        internal ExcelChartSheet(ExcelDocument document, uint sheetId) {
            Document = document;
            _sheetId = sheetId;
        }

        internal ExcelDocument Document { get; }

        /// <summary>Gets the sheet name.</summary>
        public string Name => Entry.Attribute("name") ?? string.Empty;

        /// <summary>Gets whether the sheet is hidden or very hidden.</summary>
        public bool Hidden => Entry.Attribute("state") is "hidden" or "veryHidden";

        /// <summary>Gets the chart on the sheet, or null when the sheet's drawing holds no chart.</summary>
        public ExcelChart? Chart => Frame.Exists ? new ExcelChart(this) : null;

        /// <summary>The workbook <c>sheet</c> entry of this chart sheet; throws once the sheet is removed.</summary>
        internal OfficeXmlNode Entry {
            get {
                if (TryFindEntry(out OfficeXmlNode entry, out _)) return entry;
                throw new InvalidOperationException("The chart sheet is no longer in the workbook.");
            }
        }

        /// <summary>The chart sheet part.</summary>
        internal ExcelPartRef Part {
            get {
                if (TryFindEntry(out _, out ExcelPartRef part)) return part;
                throw new InvalidOperationException("The chart sheet is no longer in the workbook.");
            }
        }

        /// <summary>The chart sheet's drawing part.</summary>
        internal ExcelPartRef DrawingPart => Part.Drawings;

        /// <summary>The chart's graphic frame in the chart sheet drawing, or none.</summary>
        internal OfficeXmlNode Frame {
            get {
                OfficeXmlNode root = DrawingPart.Root;
                if (root.IsNone) return OfficeXmlNode.None;
                foreach (OfficeXmlNode frame in root.Descendants(Xdr, "graphicFrame")) {
                    if (frame.Child(A, "graphic").Child(A, "graphicData").Child(C, "chart").Exists) return frame;
                }
                return OfficeXmlNode.None;
            }
        }

        private bool TryFindEntry(out OfficeXmlNode entry, out ExcelPartRef part) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef workbook = ExcelPartRef.Workbook(Document);
            foreach (OfficeXmlNode sheet in workbook.Root.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet")) {
                if (sheet.UInt32Attribute("sheetId") != _sheetId) continue;
                part = workbook.GetPartById(sheet.Attribute(OfficeXmlNamespaces.Relationships, "id"));
                entry = sheet;
                if (part.Kind == ExcelPartKind.Chartsheet) return true;
                break;
            }
            entry = OfficeXmlNode.None;
            part = default;
            return false;
        }

        /// <summary>
        /// Removes the chart sheet, its drawing and its chart, together with names scoped to the sheet.
        /// </summary>
        /// <exception cref="InvalidOperationException">The sheet was already removed, or it is the workbook's last visible sheet.</exception>
        public void Remove() => Document.RemoveChartSheet(this);
    }
}
