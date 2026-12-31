using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Xlsb.Projection;
using System.Xml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>Builds validated BIFF12 worksheet geometry records for a newly generated sheet.</summary>
    internal sealed class XlsbWorksheetGeometryPlan {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int BrtColInfo = 60;
        private const int BrtBeginWsViews = 133;
        private const int BrtEndWsViews = 134;
        private const int BrtBeginWsView = 137;
        private const int BrtEndWsView = 138;
        private const int BrtPane = 151;
        private const int BrtSelection = 152;
        private const int BrtMergeCell = 176;
        private const int BrtBeginMergeCells = 177;
        private const int BrtEndMergeCells = 178;
        private const int BrtBeginColInfos = 390;
        private const int BrtEndColInfos = 391;
        private const int BrtWsFmtInfo = 485;

        private XlsbWorksheetGeometryPlan(
            byte[] dimensionPayload,
            List<XlsbGeneratedRecord> prefixRecords,
            Dictionary<int, byte[]> rowProperties,
            List<XlsbGeneratedRecord> suffixRecords) {
            DimensionPayload = dimensionPayload;
            PrefixRecords = prefixRecords.AsReadOnly();
            RowProperties = rowProperties;
            SuffixRecords = suffixRecords.AsReadOnly();
        }

        internal byte[] DimensionPayload { get; }

        internal IReadOnlyList<XlsbGeneratedRecord> PrefixRecords { get; }

        internal IReadOnlyDictionary<int, byte[]> RowProperties { get; }

        internal IReadOnlyList<XlsbGeneratedRecord> SuffixRecords { get; }

        internal static XlsbWorksheetGeometryPlan Create(
            ExcelSheet sheet,
            IReadOnlyList<XlsbWriteCell> cells,
            int cellFormatCount) {
            ArgumentNullException.ThrowIfNull(sheet);
            ArgumentNullException.ThrowIfNull(cells);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(cellFormatCount);

            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            ExcelWorksheetGrid grid = sheet.GetOrCreateSheetData();
            ValidateWorksheetChildren(worksheet, sheet.Name);
            EnsureOnlyAttributes(grid.RootBesideVirtualRows, sheet.Name);

            List<XlsbCellRange> merges = ReadMergedRanges(worksheet, sheet.Name);
            byte[] dimension = CreateDimensionPayload(worksheet.Child(Spreadsheet, "dimension"), cells, merges, sheet.Name);
            var prefix = new List<XlsbGeneratedRecord>();
            AppendPaneRecord(prefix, worksheet.Child(Spreadsheet, "sheetViews"), sheet.Name);
            AppendFormatRecord(prefix, worksheet.Child(Spreadsheet, "sheetFormatPr"), sheet.Name);
            AppendColumnRecords(prefix, worksheet.Child(Spreadsheet, "cols"), cellFormatCount, sheet.Name);
            Dictionary<int, byte[]> rows = CreateRowProperties(grid, cellFormatCount, sheet.Name,
                ReadDouble(worksheet.Child(Spreadsheet, "sheetFormatPr"), "defaultRowHeight") ?? 15D);
            List<XlsbGeneratedRecord> suffix = CreateMergeRecords(merges);
            return new XlsbWorksheetGeometryPlan(dimension, prefix, rows, suffix);
        }

        /// <summary>Only the used range, for a worksheet whose layout (views, columns, rows, merged cells) the save leaves out.</summary>
        internal static XlsbWorksheetGeometryPlan CellsOnly(ExcelSheet sheet, IReadOnlyList<XlsbWriteCell> cells) =>
            new XlsbWorksheetGeometryPlan(
                CreateDimensionPayload(OfficeXmlNode.None, cells, Array.Empty<XlsbCellRange>(), sheet.Name),
                new List<XlsbGeneratedRecord>(), new Dictionary<int, byte[]>(), new List<XlsbGeneratedRecord>());

        private static void ValidateWorksheetChildren(OfficeXmlNode worksheet, string sheetName) {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (!XlsbWorksheetContent.IsSupported(child)) {
                    // A collecting save has already reported this element under its own code and leaves it out; the
                    // layout it can encode is still written.
                    if (XlsbWriteLoss.Collecting) continue;
                    throw new NotSupportedException($"Native XLSB generation does not yet support worksheet metadata '{child.LocalName}' on worksheet '{sheetName}'.");
                }
                if (XlsbWorksheetContent.IsRepeatable(child)) continue;

                if (!seen.Add(child.LocalName)) {
                    throw new NotSupportedException($"Native XLSB generation requires at most one '{child.LocalName}' element on worksheet '{sheetName}'.");
                }
            }

            EnsureOnlyAttributes(worksheet, sheetName);
            OfficeXmlNode dimension = worksheet.Child(Spreadsheet, "dimension");
            if (dimension.Exists) EnsureOnlyAttributes(dimension, sheetName, "ref");
        }

        private static byte[] CreateDimensionPayload(
            OfficeXmlNode dimension,
            IReadOnlyList<XlsbWriteCell> cells,
            IReadOnlyList<XlsbCellRange> merges,
            string sheetName) {
            int firstRow = int.MaxValue;
            int firstColumn = int.MaxValue;
            int lastRow = 0;
            int lastColumn = 0;

            if (dimension.Attribute("ref") is string reference && reference.Length != 0) {
                if (!TryParseRange(reference, out int dimensionFirstRow, out int dimensionFirstColumn, out int dimensionLastRow, out int dimensionLastColumn)) {
                    throw new NotSupportedException($"Native XLSB generation cannot encode invalid worksheet dimension '{reference}' on worksheet '{sheetName}'.");
                }
                IncludeRange(ref firstRow, ref firstColumn, ref lastRow, ref lastColumn,
                    dimensionFirstRow, dimensionFirstColumn, dimensionLastRow, dimensionLastColumn);
            }

            foreach (XlsbWriteCell cell in cells) {
                IncludeRange(ref firstRow, ref firstColumn, ref lastRow, ref lastColumn,
                    cell.Row, cell.Column, cell.Row, cell.Column);
            }
            foreach (XlsbCellRange merge in merges) {
                IncludeRange(ref firstRow, ref firstColumn, ref lastRow, ref lastColumn,
                    merge.FirstRow, merge.FirstColumn, merge.LastRow, merge.LastColumn);
            }

            if (lastRow == 0) firstRow = firstColumn = lastRow = lastColumn = 1;
            using var payload = new MemoryStream(16);
            WriteUInt32(payload, checked((uint)(firstRow - 1)));
            WriteUInt32(payload, checked((uint)(lastRow - 1)));
            WriteUInt32(payload, checked((uint)(firstColumn - 1)));
            WriteUInt32(payload, checked((uint)(lastColumn - 1)));
            return payload.ToArray();
        }

        internal static void AppendFormatRecord(
            List<XlsbGeneratedRecord> records,
            OfficeXmlNode format,
            string sheetName) {
            if (format.IsNone) return;
            EnsureOnlyAttributes(format, sheetName,
                "baseColWidth", "defaultColWidth", "defaultRowHeight", "customHeight", "zeroHeight", "thickTop", "thickBottom", "outlineLevelRow", "outlineLevelCol");
            if (format.FirstChild.Exists) ThrowUnsupportedContent(format, sheetName);

            double? columnWidth = ReadDouble(format, "defaultColWidth");
            uint baseColumnWidth = ReadUInt32(format, "baseColWidth") ?? 8U;
            double rowHeight = ReadDouble(format, "defaultRowHeight") ?? 15D;
            if (columnWidth.HasValue) {
                ValidateFiniteRange(columnWidth.Value, 0D, ushort.MaxValue / 256D, "default column width", sheetName);
            } else if (baseColumnWidth > byte.MaxValue) {
                throw new NotSupportedException($"Native XLSB generation cannot encode base column width {baseColumnWidth} on worksheet '{sheetName}'.");
            }
            ValidateFiniteRange(rowHeight, 0D, ushort.MaxValue / 20D, "default row height", sheetName);
            byte rowOutline = ReadByte(format, "outlineLevelRow") ?? 0;
            byte columnOutline = ReadByte(format, "outlineLevelCol") ?? 0;
            if (rowOutline > 7 || columnOutline > 7) {
                throw new NotSupportedException($"Native XLSB generation supports worksheet outline levels from 0 through 7 on worksheet '{sheetName}'.");
            }

            using var payload = new MemoryStream(12);
            // An implicit width remains font-dependent; cchDefColWidth is ignored for an explicit dxGCol.
            WriteUInt32(payload, columnWidth.HasValue ? checked((uint)Math.Floor(columnWidth.Value * 256D)) : uint.MaxValue);
            WriteUInt16(payload, columnWidth.HasValue ? (ushort)8 : checked((ushort)baseColumnWidth));
            WriteUInt16(payload, checked((ushort)Math.Round(rowHeight * 20D, MidpointRounding.AwayFromZero)));
            uint flags = (ReadBoolean(format, "customHeight") == true ? 0x01U : 0U)
                | (ReadBoolean(format, "zeroHeight") == true ? 0x02U : 0U)
                | (ReadBoolean(format, "thickTop") == true ? 0x04U : 0U)
                | (ReadBoolean(format, "thickBottom") == true ? 0x08U : 0U)
                | ((uint)rowOutline << 16)
                | ((uint)columnOutline << 24);
            WriteUInt32(payload, flags);
            records.Add(new XlsbGeneratedRecord(BrtWsFmtInfo, payload.ToArray()));
        }

        internal static void AppendPaneRecord(List<XlsbGeneratedRecord> records, OfficeXmlNode views, string sheetName) {
            if (views.IsNone) return;
            EnsureOnlyAttributes(views, sheetName);
            OfficeXmlNode view = views.Child(Spreadsheet, "sheetView");
            if (view.IsNone || views.Children().Count != 1) {
                throw new NotSupportedException($"Native XLSB generation supports one sheet view on worksheet '{sheetName}'.");
            }

            if (ExcelDocument.HasMiscellaneousPartChildren(view)) ThrowUnsupportedContent(view, sheetName);
            OfficeXmlAttribute? unsupportedView = XlsbOpenXmlAttributeValidator.FindUnsupported(
                view, SheetViewAttributes);
            if (unsupportedView.HasValue) {
                throw new NotSupportedException($"Native XLSB generation does not yet support attribute '{unsupportedView.Value.LocalName}' with value '{unsupportedView.Value.Value}' on worksheet element 'sheetView' in worksheet '{sheetName}'.");
            }
            if ((ReadUInt32(view, "workbookViewId") ?? 0U) != 0U) {
                throw new NotSupportedException($"Native XLSB generation supports workbookViewId 0 on worksheet '{sheetName}'.");
            }
            List<OfficeXmlNode> panes = view.Children(Spreadsheet, "pane").ToList();
            if (panes.Count > 1 || view.Children().ToList().Any(child => !child.Is(Spreadsheet, "pane") && !child.Is(Spreadsheet, "selection"))) {
                throw new NotSupportedException($"Native XLSB generation supports one pane and standard selections on worksheet '{sheetName}'.");
            }
            foreach (OfficeXmlNode selection in view.Children(Spreadsheet, "selection")) {
                EnsureOnlyAttributes(selection, sheetName, "pane", "activeCell", "activeCellId", "sqref");
                if (selection.FirstChild.Exists) ThrowUnsupportedContent(selection, sheetName);
            }

            records.Add(new XlsbGeneratedRecord(BrtBeginWsViews, Array.Empty<byte>()));
            records.Add(new XlsbGeneratedRecord(BrtBeginWsView, CreateSheetViewPayload(view, sheetName)));

            OfficeXmlNode pane = panes.FirstOrDefault();
            if (pane.Exists) AppendPane(records, pane, sheetName);

            OfficeXmlNode[] selections = view.Children(Spreadsheet, "selection").ToList()
                .OrderBy(selection => selection.Attribute("pane") == null ? 0 : 1)
                .ToArray();
            if (selections.Length == 0) {
                records.Add(new XlsbGeneratedRecord(BrtSelection, CreateSelectionPayload(default, sheetName)));
            } else {
                foreach (OfficeXmlNode selection in selections) {
                    records.Add(new XlsbGeneratedRecord(BrtSelection, CreateSelectionPayload(selection, sheetName)));
                }
            }

            records.Add(new XlsbGeneratedRecord(BrtEndWsView, Array.Empty<byte>()));
            records.Add(new XlsbGeneratedRecord(BrtEndWsViews, Array.Empty<byte>()));
        }

        private static void AppendPane(List<XlsbGeneratedRecord> records, OfficeXmlNode pane, string sheetName) {

            EnsureOnlyAttributes(pane, sheetName, "xSplit", "ySplit", "topLeftCell", "activePane", "state");
            if (pane.FirstChild.Exists) ThrowUnsupportedContent(pane, sheetName);
            double horizontalSplit = ReadDouble(pane, "xSplit") ?? 0D;
            double verticalSplit = ReadDouble(pane, "ySplit") ?? 0D;
            ValidateFiniteRange(horizontalSplit, 0D, int.MaxValue, "horizontal pane split", sheetName);
            ValidateFiniteRange(verticalSplit, 0D, int.MaxValue, "vertical pane split", sheetName);

            int topRow;
            int leftColumn;
            if (!string.IsNullOrWhiteSpace(pane.Attribute("topLeftCell"))) {
                if (!ExcelA1.TryParseCellReferenceFast(pane.Attribute("topLeftCell")!, out topRow, out leftColumn)) {
                    throw new NotSupportedException($"Native XLSB generation cannot encode pane top-left cell '{pane.Attribute("topLeftCell")}' on worksheet '{sheetName}'.");
                }
            } else {
                topRow = checked((int)Math.Truncate(verticalSplit)) + 1;
                leftColumn = checked((int)Math.Truncate(horizontalSplit)) + 1;
            }

            string? paneValue = ReadPane(pane, "activePane", sheetName);
            uint activePane = paneValue == "topRight"
                ? 1U
                : paneValue == "bottomLeft"
                    ? 2U
                    : paneValue == "topLeft" ? 3U : 0U;
            string? stateValue = pane.Attribute("state");
            if (stateValue is not (null or "split" or "frozen" or "frozenSplit")) {
                throw new NotSupportedException($"Native XLSB generation cannot encode pane state '{stateValue}' on worksheet '{sheetName}'.");
            }
            byte flags = stateValue == "frozen"
                ? (byte)0x01
                : stateValue == "frozenSplit" ? (byte)0x03 : (byte)0x00;

            using var payload = new MemoryStream(29);
            WriteDouble(payload, horizontalSplit);
            WriteDouble(payload, verticalSplit);
            WriteUInt32(payload, checked((uint)(topRow - 1)));
            WriteUInt32(payload, checked((uint)(leftColumn - 1)));
            WriteUInt32(payload, activePane);
            payload.WriteByte(flags);
            records.Add(new XlsbGeneratedRecord(BrtPane, payload.ToArray()));
        }

        private static readonly string[] SheetViewAttributes = {
            "workbookViewId", "showGridLines", "tabSelected", "windowProtection", "showFormulas", "showRowColHeaders",
            "showZeros", "rightToLeft", "showRuler", "showOutlineSymbols", "defaultGridColor", "showWhiteSpace", "view",
            "topLeftCell", "colorId", "zoomScale", "zoomScaleNormal", "zoomScaleSheetLayoutView", "zoomScalePageLayoutView"
        };

        // BrtBeginWsView (MS-XLSB 2.4.307): flags, xlView, rwTop, colLeft, icvHdr, two reserved fields, wScale,
        // wScaleNormal, wScaleSLV, wScalePLV and iWbkView.
        private static byte[] CreateSheetViewPayload(OfficeXmlNode view, string sheetName) {
            ushort flags = 0;
            if (ReadBoolean(view, "windowProtection") == true) flags |= 0x0001;
            if (ReadBoolean(view, "showFormulas") == true) flags |= 0x0002;
            if (ReadBoolean(view, "showGridLines") != false) flags |= 0x0004;
            if (ReadBoolean(view, "showRowColHeaders") != false) flags |= 0x0008;
            if (ReadBoolean(view, "showZeros") != false) flags |= 0x0010;
            if (ReadBoolean(view, "rightToLeft") == true) flags |= 0x0020;
            if (ReadBoolean(view, "tabSelected") == true) flags |= 0x0040;
            if (ReadBoolean(view, "showRuler") != false) flags |= 0x0080;
            if (ReadBoolean(view, "showOutlineSymbols") != false) flags |= 0x0100;
            if (ReadBoolean(view, "defaultGridColor") != false) flags |= 0x0200;
            if (ReadBoolean(view, "showWhiteSpace") == false) flags |= 0x0400;

            string? viewType = view.Attribute("view");
            if (viewType is not (null or "normal" or "pageBreakPreview" or "pageLayout")) {
                throw new NotSupportedException($"Native XLSB generation cannot encode view '{viewType}' on worksheet '{sheetName}'.");
            }
            uint xlView = viewType == "pageBreakPreview" ? 1U : viewType == "pageLayout" ? 2U : 0U;
            int topRow = 1, leftColumn = 1;
            if (!string.IsNullOrEmpty(view.Attribute("topLeftCell"))
                && !ExcelA1.TryParseCellReferenceFast(view.Attribute("topLeftCell")!, out topRow, out leftColumn)) {
                throw new NotSupportedException($"Native XLSB generation cannot encode sheet view top-left cell '{view.Attribute("topLeftCell")}' on worksheet '{sheetName}'.");
            }
            uint gridColor = ReadUInt32(view, "colorId") ?? 64U;
            if (gridColor > byte.MaxValue) {
                throw new NotSupportedException($"Native XLSB generation cannot encode sheet view grid color {gridColor} on worksheet '{sheetName}'.");
            }

            using var payload = new MemoryStream(30);
            WriteUInt16(payload, flags);
            WriteUInt32(payload, xlView);
            WriteUInt32(payload, checked((uint)(topRow - 1)));
            WriteUInt32(payload, checked((uint)(leftColumn - 1)));
            payload.WriteByte((byte)gridColor);
            payload.WriteByte(0);
            WriteUInt16(payload, 0);
            WriteUInt16(payload, ToZoom(ReadUInt32(view, "zoomScale"), 100U, "zoomScale", sheetName));
            WriteUInt16(payload, ToZoom(ReadUInt32(view, "zoomScaleNormal"), 0U, "zoomScaleNormal", sheetName));
            WriteUInt16(payload, ToZoom(ReadUInt32(view, "zoomScaleSheetLayoutView"), 0U, "zoomScaleSheetLayoutView", sheetName));
            WriteUInt16(payload, ToZoom(ReadUInt32(view, "zoomScalePageLayoutView"), 0U, "zoomScalePageLayoutView", sheetName));
            WriteUInt32(payload, 0U);
            return payload.ToArray();
        }

        // wScale is 10 through 400; the other zoom fields also allow 0, which means 100.
        private static ushort ToZoom(uint? value, uint fallback, string attribute, string sheetName) {
            uint zoom = value ?? fallback;
            if (zoom == 0U && fallback == 0U) return 0;
            if (zoom < 10U || zoom > 400U) {
                throw new NotSupportedException($"Native XLSB generation cannot encode {attribute} {zoom} on worksheet '{sheetName}'.");
            }
            return (ushort)zoom;
        }

        private const int MaximumSelectionRanges = Read.XlsbWorksheetViewReader.MaximumSelectionRanges;

        private static byte[] CreateSelectionPayload(OfficeXmlNode selection, string sheetName) {
            uint pane = ReadPane(selection, "pane", sheetName) switch {
                "topRight" => 1U,
                "bottomLeft" => 2U,
                "bottomRight" => 0U,
                _ => 3U
            };
            string activeCellReference = selection.Attribute("activeCell") ?? "A1";
            if (!ExcelA1.TryParseCellReferenceFast(activeCellReference, out int activeRow, out int activeColumn)) {
                throw new NotSupportedException($"Native XLSB generation cannot encode active selection cell '{activeCellReference}' on worksheet '{sheetName}'.");
            }

            string selectedReference = selection.Attribute("sqref")?.Trim() ?? activeCellReference;
            string[] ranges = selectedReference.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            uint activeCellId = ReadUInt32(selection, "activeCellId") ?? 0U;
            if (ranges.Length == 0 || ranges.Length > MaximumSelectionRanges || activeCellId >= ranges.Length) {
                throw new NotSupportedException($"Native XLSB generation cannot encode the selection '{selectedReference}' on worksheet '{sheetName}'.");
            }

            using var payload = new MemoryStream(36);
            WriteUInt32(payload, pane);
            WriteUInt32(payload, checked((uint)(activeRow - 1)));
            WriteUInt32(payload, checked((uint)(activeColumn - 1)));
            WriteUInt32(payload, activeCellId);
            WriteUInt32(payload, (uint)ranges.Length);
            foreach (string range in ranges) {
                if (!TryParseRange(range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                    throw new NotSupportedException($"Native XLSB generation cannot encode the selected range '{range}' on worksheet '{sheetName}'.");
                }
                WriteUInt32(payload, checked((uint)(firstRow - 1)));
                WriteUInt32(payload, checked((uint)(lastRow - 1)));
                WriteUInt32(payload, checked((uint)(firstColumn - 1)));
                WriteUInt32(payload, checked((uint)(lastColumn - 1)));
            }
            return payload.ToArray();
        }

        internal static void AppendColumnRecords(
            List<XlsbGeneratedRecord> records,
            OfficeXmlNode columns,
            int cellFormatCount,
            string sheetName) {
            if (columns.IsNone) return;
            EnsureOnlyAttributes(columns, sheetName);
            List<OfficeXmlNode> definitions = columns.Children(Spreadsheet, "col").ToList();
            if (definitions.Count != columns.Children().Count) ThrowUnsupportedContent(columns, sheetName);
            if (definitions.Count == 0) return;

            records.Add(new XlsbGeneratedRecord(BrtBeginColInfos, Array.Empty<byte>()));
            uint previousLast = 0;
            bool hasPrevious = false;
            foreach (OfficeXmlNode column in definitions) {
                EnsureOnlyAttributes(column, sheetName,
                    "min", "max", "width", "style", "hidden", "bestFit", "customWidth", "phonetic", "outlineLevel", "collapsed");
                if (column.FirstChild.Exists) ThrowUnsupportedContent(column, sheetName);
                uint first = ReadUInt32(column, "min") ?? 0U;
                uint last = ReadUInt32(column, "max") ?? 0U;
                if (first < 1U || first > last || last > ExcelA1.MaxColumns || (hasPrevious && first <= previousLast)) {
                    throw new NotSupportedException($"Native XLSB generation requires ordered, non-overlapping column ranges on worksheet '{sheetName}'.");
                }
                previousLast = last;
                hasPrevious = true;
                double width = ReadDouble(column, "width") ?? 0D;
                ValidateFiniteRange(width, 0D, 255D, "column width", sheetName);
                uint style = ReadUInt32(column, "style") ?? 0U;
                ValidateStyleIndex(style, cellFormatCount, $"column {first}", sheetName);
                byte outline = ReadByte(column, "outlineLevel") ?? 0;
                if (outline > 7) {
                    throw new NotSupportedException($"Native XLSB generation supports column outline levels from 0 through 7 on worksheet '{sheetName}'.");
                }

                ushort flags = (ushort)((ReadBoolean(column, "hidden") == true ? 0x0001 : 0)
                    | (ReadBoolean(column, "customWidth") == true ? 0x0002 : 0)
                    | (ReadBoolean(column, "bestFit") == true ? 0x0004 : 0)
                    | (ReadBoolean(column, "phonetic") == true ? 0x0008 : 0)
                    | (outline << 8)
                    | (ReadBoolean(column, "collapsed") == true ? 0x1000 : 0));
                using var payload = new MemoryStream(18);
                WriteUInt32(payload, first - 1U);
                WriteUInt32(payload, last - 1U);
                WriteUInt32(payload, checked((uint)Math.Round(width * 256D, MidpointRounding.AwayFromZero)));
                WriteUInt32(payload, style);
                WriteUInt16(payload, flags);
                records.Add(new XlsbGeneratedRecord(BrtColInfo, payload.ToArray()));
            }
            records.Add(new XlsbGeneratedRecord(BrtEndColInfos, Array.Empty<byte>()));
        }

        private static Dictionary<int, byte[]> CreateRowProperties(
            ExcelWorksheetGrid sheetData,
            int cellFormatCount,
            string sheetName,
            double defaultHeight) {
            var result = new Dictionary<int, byte[]>();
            byte[]? plainRow = null;
            foreach (ExcelGridRow row in sheetData.Rows) {
                int index = ReadRowIndex(row, sheetName);
                if (result.ContainsKey(index)) throw new NotSupportedException($"Native XLSB generation found row {index + 1} twice on worksheet '{sheetName}'.");
                // A row without markup has no settings, so all of those have the same bytes.
                result.Add(index, !row.IsVirtual ? CreateRowProperties(row, cellFormatCount, sheetName, defaultHeight)
                    : plainRow ??= CreateRowProperties(new ExcelGridRow(checked(index + 1)), cellFormatCount, sheetName, defaultHeight));
            }
            return result;
        }

        /// <summary>The zero-based position of a row whose content the cell writers can carry.</summary>
        internal static int ReadRowIndex(ExcelGridRow row, string sheetName) {
            if (!row.IsVirtual && row.MarkupCells.Count != ExcelGridMarkup.ChildCount(row.Markup))
                throw new NotSupportedException($"Native XLSB generation does not yet support child content in worksheet row in worksheet '{sheetName}'.");
            uint index = row.RowIndex ?? 0U;
            if (index < 1U || index > ExcelA1.MaxRows) {
                throw new NotSupportedException($"Native XLSB generation requires row indexes from 1 through {ExcelA1.MaxRows} on worksheet '{sheetName}'.");
            }
            return checked((int)index - 1);
        }

        /// <summary>The nine bytes of BrtRowHdr that hold the format, height, outline and visibility of a row.</summary>
        internal static byte[] CreateRowProperties(ExcelGridRow row, int cellFormatCount, string sheetName, double defaultHeight) {
            uint index = row.RowIndex ?? 0U;
            EnsureOnlyAttributes(row.Markup, sheetName,
                "r", "spans", "s", "customFormat", "ht", "hidden", "customHeight", "outlineLevel", "collapsed", "thickTop", "thickBot", "ph");
            bool customFormat = row.CustomFormat == true;
            uint style = row.StyleIndex ?? 0U;
            if (!customFormat && style != 0U) {
                throw new NotSupportedException($"Native XLSB generation requires customFormat for styled row {index} on worksheet '{sheetName}'.");
            }
            ValidateStyleIndex(style, cellFormatCount, $"row {index}", sheetName);
            bool customHeight = row.CustomHeight == true;
            // An automatic height is stored too: Excel shows it as it is until the row is edited.
            double height = row.Height ?? defaultHeight;
            ValidateFiniteRange(height, 0D, ushort.MaxValue / 20D, "row height", sheetName);
            byte outline = row.OutlineLevel ?? 0;
            if (outline > 7) {
                throw new NotSupportedException($"Native XLSB generation supports row outline levels from 0 through 7 on worksheet '{sheetName}'.");
            }

            using var properties = new MemoryStream(9);
            WriteUInt32(properties, style);
            WriteUInt16(properties, checked((ushort)Math.Round(height * 20D, MidpointRounding.AwayFromZero)));
            properties.WriteByte((byte)((ReadBoolean(row.Markup, "thickTop") == true ? 0x01 : 0) | (ReadBoolean(row.Markup, "thickBot") == true ? 0x02 : 0)));
            properties.WriteByte((byte)(outline
                | (row.Collapsed == true ? 0x08 : 0)
                | (row.Hidden == true ? 0x10 : 0)
                | (customHeight ? 0x20 : 0)
                | (customFormat ? 0x40 : 0)));
            properties.WriteByte((byte)(ReadBoolean(row.Markup, "ph") == true ? 0x01 : 0));
            return properties.ToArray();
        }

        internal static List<XlsbCellRange> ReadMergedRanges(OfficeXmlNode worksheet, string sheetName) {
            OfficeXmlNode mergeCells = worksheet.Child(Spreadsheet, "mergeCells");
            var result = new List<XlsbCellRange>();
            if (mergeCells.IsNone) return result;
            EnsureOnlyAttributes(mergeCells, sheetName, "count");
            List<OfficeXmlNode> definitions = mergeCells.Children(Spreadsheet, "mergeCell").ToList();
            if (definitions.Count != mergeCells.Children().Count) ThrowUnsupportedContent(mergeCells, sheetName);
            if (ReadUInt32(mergeCells, "count") is uint declared && declared != definitions.Count) {
                throw new NotSupportedException($"Native XLSB generation found a mismatched merged-cell count on worksheet '{sheetName}'.");
            }
            foreach (OfficeXmlNode merge in definitions) {
                EnsureOnlyAttributes(merge, sheetName, "ref");
                if (merge.FirstChild.Exists || !TryParseRange(merge.Attribute("ref"), out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                    throw new NotSupportedException($"Native XLSB generation cannot encode merged range '{merge.Attribute("ref")}' on worksheet '{sheetName}'.");
                }
                result.Add(new XlsbCellRange(firstRow, lastRow, firstColumn, lastColumn));
            }
            return result;
        }

        internal static List<XlsbGeneratedRecord> CreateMergeRecords(IReadOnlyList<XlsbCellRange> merges) {
            var records = new List<XlsbGeneratedRecord>();
            if (merges.Count == 0) return records;
            using var begin = new MemoryStream(4);
            WriteUInt32(begin, checked((uint)merges.Count));
            records.Add(new XlsbGeneratedRecord(BrtBeginMergeCells, begin.ToArray()));
            foreach (XlsbCellRange merge in merges) {
                using var payload = new MemoryStream(16);
                WriteUInt32(payload, checked((uint)(merge.FirstRow - 1)));
                WriteUInt32(payload, checked((uint)(merge.LastRow - 1)));
                WriteUInt32(payload, checked((uint)(merge.FirstColumn - 1)));
                WriteUInt32(payload, checked((uint)(merge.LastColumn - 1)));
                records.Add(new XlsbGeneratedRecord(BrtMergeCell, payload.ToArray()));
            }
            records.Add(new XlsbGeneratedRecord(BrtEndMergeCells, Array.Empty<byte>()));
            return records;
        }

        private static bool TryParseRange(
            string? reference,
            out int firstRow,
            out int firstColumn,
            out int lastRow,
            out int lastColumn) {
            firstRow = firstColumn = lastRow = lastColumn = 0;
            if (string.IsNullOrWhiteSpace(reference)) return false;
            if (ExcelA1.TryParseRange(reference!, out firstRow, out firstColumn, out lastRow, out lastColumn)) return true;
            if (!ExcelA1.TryParseCellReferenceFast(reference!, out firstRow, out firstColumn)) return false;
            lastRow = firstRow;
            lastColumn = firstColumn;
            return true;
        }

        private static void IncludeRange(
            ref int firstRow,
            ref int firstColumn,
            ref int lastRow,
            ref int lastColumn,
            int rangeFirstRow,
            int rangeFirstColumn,
            int rangeLastRow,
            int rangeLastColumn) {
            firstRow = Math.Min(firstRow, rangeFirstRow);
            firstColumn = Math.Min(firstColumn, rangeFirstColumn);
            lastRow = Math.Max(lastRow, rangeLastRow);
            lastColumn = Math.Max(lastColumn, rangeLastColumn);
        }

        private static void ValidateFiniteRange(double value, double minimum, double maximum, string detail, string sheetName) {
            if (double.IsNaN(value) || double.IsInfinity(value) || value < minimum || value > maximum) {
                throw new NotSupportedException($"Native XLSB generation cannot encode {detail} {value} on worksheet '{sheetName}'.");
            }
        }

        private static void ValidateStyleIndex(uint styleIndex, int cellFormatCount, string detail, string sheetName) {
            if (styleIndex >= cellFormatCount) {
                throw new NotSupportedException($"Native XLSB generation found {detail} on worksheet '{sheetName}' with missing style index {styleIndex}.");
            }
        }

        private static void EnsureOnlyAttributes(OfficeXmlNode element, string sheetName, params string[] allowedNames) {
            if (ExcelDocument.HasMiscellaneousPartChildren(element)) ThrowUnsupportedContent(element, sheetName);
            foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                if (XlsbEditorMarkup.IsIgnorable(attribute)) continue;
                if (attribute.NamespaceUri.Length != 0 || !allowedNames.Contains(attribute.LocalName)) {
                    throw new NotSupportedException($"Native XLSB generation does not yet support attribute '{attribute.LocalName}' on worksheet element '{element.LocalName}' in worksheet '{sheetName}'.");
                }
            }
        }

        private static void ThrowUnsupportedContent(OfficeXmlNode element, string sheetName) =>
            throw new NotSupportedException($"Native XLSB generation does not yet support child content in worksheet element '{element.LocalName}' on worksheet '{sheetName}'.");

        private static string? ReadPane(OfficeXmlNode node, string name, string sheetName) {
            string? value = node.Attribute(name);
            if (value is not (null or "topLeft" or "topRight" or "bottomLeft" or "bottomRight")) {
                throw new NotSupportedException($"Native XLSB generation cannot encode pane '{value}' on worksheet '{sheetName}'.");
            }
            return value;
        }

        private static uint? ReadUInt32(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string value ? XmlConvert.ToUInt32(value) : null;

        private static byte? ReadByte(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string value ? XmlConvert.ToByte(value) : null;

        private static double? ReadDouble(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string value ? XmlConvert.ToDouble(value) : null;

        private static bool? ReadBoolean(OfficeXmlNode node, string name) =>
            node.Attribute(name) is string value ? XmlConvert.ToBoolean(value) : null;

        private static void WriteDouble(Stream stream, double value) {
            byte[] bytes = BitConverter.GetBytes(value);
            stream.Write(bytes, 0, bytes.Length);
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
        }

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
            stream.WriteByte((byte)(value >> 16));
            stream.WriteByte((byte)(value >> 24));
        }
    }

}
