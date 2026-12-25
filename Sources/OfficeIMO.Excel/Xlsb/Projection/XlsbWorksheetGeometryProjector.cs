using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.Xlsb.Model;

namespace OfficeIMO.Excel.Xlsb.Projection {
    /// <summary>Projects and validates preservation-owned XLSB worksheet geometry.</summary>
    internal static class XlsbWorksheetGeometryProjector {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        internal static void Apply(ExcelSheet targetSheet, XlsbSheet sourceSheet) {
            ArgumentNullException.ThrowIfNull(targetSheet);
            ArgumentNullException.ThrowIfNull(sourceSheet);

            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(targetSheet);
            worksheet.RemoveChildren(Spreadsheet, "sheetViews");
            XlsbWorksheetGeometryMarkup.WriteBeforeGrid(worksheet, sourceSheet);
            ApplyRows(targetSheet.GetOrCreateSheetData(), sourceSheet.Rows);
            XlsbWorksheetGeometryMarkup.WriteMerges(worksheet, sourceSheet.MergedRanges);

            targetSheet.EnsureWorksheetElementOrder(save: false);
            targetSheet.SaveWorksheetMetadata();
        }

        internal static void ValidateUnchanged(ExcelSheet sheet, XlsbSheet sourceSheet) {
            OfficeXmlNode worksheet = XlsbWorksheetMarkup.Root(sheet);
            string? unsupportedChild = Write.XlsbWorksheetContent.FindUnsupported(worksheet);
            if (unsupportedChild != null) ThrowGeometryMutation(sheet, unsupportedChild);

            ValidateDimension(worksheet, sourceSheet, sheet);

            var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, "worksheet");
            var expected = new OfficeXmlNode(tree, tree.Root);
            XlsbWorksheetGeometryMarkup.WriteBeforeGrid(expected, sourceSheet, tabSelected: false);
            XlsbWorksheetGeometryMarkup.WriteMerges(expected, sourceSheet.MergedRanges);

            // The rewrite takes tab selection from the workbook model.
            List<OfficeXmlNode> actualViews = worksheet.Children(Spreadsheet, "sheetViews").ToList();
            OfficeXmlNode expectedViews = expected.Child(Spreadsheet, "sheetViews");
            OfficeXmlNode actualView = actualViews.Count == 1 ? WithoutTabSelection(actualViews[0]) : default;
            bool equivalentDefaultView = ExcelSheet.IsNeutralSheetViews(expectedViews)
                && (actualViews.Count == 0 || actualViews.Count == 1 && ExcelSheet.IsNeutralSheetViews(actualView));
            if (!equivalentDefaultView && (actualViews.Count != 1 || !XlsbProjectionXmlComparer.SameContent(actualView, expectedViews))) {
                ThrowGeometryMutation(sheet, "worksheet panes");
            }
            ValidateSingleElement(worksheet, expected.Child(Spreadsheet, "sheetFormatPr"), "sheetFormatPr", sheet, "worksheet defaults");
            ValidateSingleElement(worksheet, expected.Child(Spreadsheet, "cols"), "cols", sheet, "column metadata");
            ValidateSingleElement(worksheet, expected.Child(Spreadsheet, "mergeCells"), "mergeCells", sheet, "merged ranges");
            ValidateRows(sheet.GetOrCreateSheetData(), sourceSheet, sheet);
        }

        private static OfficeXmlNode WithoutTabSelection(OfficeXmlNode views) {
            OfficeXmlNode copy = views.Clone(preserveMarkup: true);
            foreach (OfficeXmlNode view in copy.Children(Spreadsheet, "sheetView")) view.RemoveAttribute("tabSelected");
            return copy;
        }

        private static void ValidateDimension(OfficeXmlNode worksheet, XlsbSheet sourceSheet, ExcelSheet sheet) {
            List<OfficeXmlNode> dimensions = worksheet.Children(Spreadsheet, "dimension").ToList();
            // An unstored BrtWsDim accepts only a dimension derived from the current cells.
            if (sourceSheet.UsedRange == null && dimensions.Count == 0) return;
            int firstRow = 0, firstColumn = 0, lastRow = 0, lastColumn = 0;
            if (dimensions.Count != 1
                || !TryParseDimension(dimensions[0].Attribute("ref"), out firstRow, out firstColumn, out lastRow, out lastColumn)) {
                ThrowGeometryMutation(sheet, "worksheet dimension");
            }

            string currentReference = ExcelSheet.ComputeSheetDimensionReference(sheet.GetOrCreateSheetData());
            if (!TryParseDimension(currentReference, out int currentFirstRow, out int currentFirstColumn, out int currentLastRow, out int currentLastColumn)) {
                ThrowGeometryMutation(sheet, "worksheet dimension");
            }
            int minimumRow = sourceSheet.UsedRange == null ? currentFirstRow : Math.Min(sourceSheet.UsedRange.FirstRow, currentFirstRow);
            int minimumColumn = sourceSheet.UsedRange == null ? currentFirstColumn : Math.Min(sourceSheet.UsedRange.FirstColumn, currentFirstColumn);
            int maximumRow = sourceSheet.UsedRange == null ? currentLastRow : Math.Max(sourceSheet.UsedRange.LastRow, currentLastRow);
            int maximumColumn = sourceSheet.UsedRange == null ? currentLastColumn : Math.Max(sourceSheet.UsedRange.LastColumn, currentLastColumn);
            if (firstRow < minimumRow || firstColumn < minimumColumn || lastRow > maximumRow || lastColumn > maximumColumn)
                ThrowGeometryMutation(sheet, "worksheet dimension");
        }

        private static bool TryParseDimension(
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

        private static void ApplyRows(ExcelWorksheetGrid sheetData, IReadOnlyList<XlsbRowInfo> sourceRows) {
            var rows = sheetData.Rows
                .Where(row => row.RowIndex is > 0U)
                .ToDictionary(row => checked((int)row.RowIndex!.Value));
            foreach (XlsbRowInfo source in sourceRows) {
                if (!rows.TryGetValue(source.Row, out ExcelGridRow? row)) {
                    row = new ExcelGridRow(source.Row);
                    sheetData.Append(row);
                    rows.Add(source.Row, row);
                }
                ApplyRowMetadata(row, source);
            }

            ExcelGridRow[] ordered = sheetData.Rows
                .OrderBy(row => row.RowIndex ?? uint.MaxValue)
                .ToArray();
            sheetData.ClearRows();
            foreach (ExcelGridRow row in ordered) sheetData.Append(row);
        }

        private static void ApplyRowMetadata(ExcelGridRow row, XlsbRowInfo? source) {
            if (source == null) return;
            if (source.StoresHeight) row.Height = source.HeightTwips / 20D;
            if (source.CustomHeight) row.CustomHeight = true;
            if (source.Hidden) row.Hidden = true;
            if (source.OutlineLevel != 0) row.OutlineLevel = source.OutlineLevel;
            if (source.Collapsed) row.Collapsed = true;
            if (source.CustomFormat) {
                row.StyleIndex = source.StyleIndex;
                row.CustomFormat = true;
            }
            if (source.ThickTop) row.Markup.SetBooleanAttribute("thickTop", true);
            if (source.ThickBottom) row.Markup.SetBooleanAttribute("thickBot", true);
            if (source.Phonetic) row.Markup.SetBooleanAttribute("ph", true);
        }

        private static void ValidateSingleElement(OfficeXmlNode worksheet, OfficeXmlNode expected, string localName,
            ExcelSheet sheet, string detail) {
            if (!XlsbWorksheetMarkup.MatchesChild(worksheet, localName, expected)) ThrowGeometryMutation(sheet, detail);
        }

        private static void ValidateRows(ExcelWorksheetGrid? sheetData, XlsbSheet sourceSheet, ExcelSheet sheet) {
            if (sheetData == null) {
                if (sourceSheet.Rows.Count != 0 || sourceSheet.Cells.Count != 0) {
                    ThrowGeometryMutation(sheet, "row metadata");
                }
                return;
            }

            var sourceRows = sourceSheet.Rows.ToDictionary(row => row.Row);
            var foundSourceRows = new HashSet<int>();
            foreach (ExcelGridRow actualRow in sheetData.Rows) {
                int rowIndex = checked((int)(actualRow.RowIndex ?? 0U));
                if (rowIndex <= 0 || actualRow.MarkupCells.Count != ExcelGridMarkup.ChildCount(actualRow.Markup)) {
                    ThrowGeometryMutation(sheet, "row metadata");
                }

                sourceRows.TryGetValue(rowIndex, out XlsbRowInfo? sourceRow);
                var expectedRow = new ExcelGridRow { RowIndex = checked((uint)rowIndex) };
                ApplyRowMetadata(expectedRow, sourceRow);
                ExcelGridRow metadataOnly = (ExcelGridRow)actualRow.Clone();
                ExcelGridMarkup.ClearChildren(metadataOnly.Markup);
                if (!XlsbProjectionXmlComparer.SameContent(metadataOnly.Markup, expectedRow.Markup)) {
                    ThrowGeometryMutation(sheet, $"row {rowIndex} metadata");
                }
                if (sourceRow != null) foundSourceRows.Add(rowIndex);
            }

            if (foundSourceRows.Count != sourceRows.Count) {
                ThrowGeometryMutation(sheet, "row metadata");
            }
        }

        private static void ThrowGeometryMutation(ExcelSheet sheet, string detail) {
            throw new NotSupportedException($"Native XLSB rewriting preserves but cannot modify {detail} on worksheet '{sheet.Name}'. Save as .xlsx to retain that change.");
        }
    }
}
