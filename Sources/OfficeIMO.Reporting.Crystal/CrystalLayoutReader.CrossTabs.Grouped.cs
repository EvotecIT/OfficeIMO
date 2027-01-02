using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportCrossTabItem ReadGroupedCrossTabItem(CrystalRecordReader records, CrystalCrossTabBinding binding,
        (double Width, double Height) size, int x, int y, int labelWidth, int headingHeight) {
        var (left, top) = ReadObjectPosition(records);
        Require(left == Points(x) && top == Points(y), "Grouped cross-tab origin");
        Require(ReadObjectFormat(records, out bool grows, expectedTail: CrossTabObjectFormatTail, sizingOption: 0) == 0 && grows
            && ReadTextBorder(records) == default, "Grouped cross-tab frame");
        // The last four styles are inactive on both of the qualified Crystal XI matrices.
        ReadCrossTabGrid(records, calendarColumns: true);

        var labels = new Dictionary<int, (ReportCrossTabCellStyle Style, ReportRectangle Bounds)>();
        var literals = new Dictionary<ReportRectangle, (string Text, ReportCrossTabCellStyle Style)>();
        var cells = new Dictionary<(int Row, int Column), (int X, int Y, int Width, int Height)>();
        var measureStyles = new ReportCrossTabCellStyle?[2];
        var prototypes = new CrossTabPrototypes(binding.Rows.Count, binding.Columns.Count);
        CrystalCrossTabRecords.ReadBody(records, _token, (tag, schema, record) => {
            Require(schema == Schema, "Grouped cross-tab print record schema");
            if (prototypes.Read(tag, record, ReadString)) return;
            switch (tag) {
                case 0x00a1:
                    var (field, style, bounds) = ReadCrossTabField(records, record, CrystalSavedFieldType.String);
                    Require(field is ("Row #1 Name", 4, 2) or ("Row #2 Name", 4, 0)
                        or ("Column #1 Name", 4, 1) or ("Column #2 Name", 4, 3), "Grouped cross-tab heading field");
                    Require(!labels.ContainsKey(field.Index), "Duplicate grouped cross-tab heading");
                    labels.Add(field.Index, (style, bounds));
                    break;
                case 0x00a7:
                    var (text, literalStyle, literalBounds) = ReadCrossTabTotalLabel(records, record);
                    Require(literals.Count < 12 && !literals.ContainsKey(literalBounds), "Duplicate or additional grouped cross-tab label");
                    literals.Add(literalBounds, (text, literalStyle));
                    break;
                case 0x00d7:
                    ReadSummaryCell(record);
                    break;
                case 0x00e5:
                    // The program already bound this axis to its separately qualified group formula.
                    break;
                case 0x00d8: case 0x00df: case 0x00e0: case 0x00e6: case 0x017f:
                    Require(record.Remaining == 0, "Grouped cross-tab print boundary");
                    break;
                case 0x017e:
                    Require(record.Matches([0, 0, 0, 0]), "Additional grouped cross-tab members");
                    break;
                default:
                    throw Unsupported($"Grouped cross-tab print record {tag:x4} is outside the positioned layout profile.");
            }
        });
        Require(!prototypes.HasUnknownOption, "Cross-tab axis prototype options");
        prototypes.Validate(required: true, (rows, index) => (rows ? binding.Rows : binding.Columns)[index].Field.Name);
        Require(labels.Count == 4 && literals.Count == 12 && cells.Count == 9,
            "Incomplete grouped cross-tab grid prototype");
        var rowStyle = labels[2].Style;
        var columnStyle = labels[1].Style;
        Require(labels[0].Style == rowStyle && labels[3].Style == columnStyle, "Grouped cross-tab heading styles");
        var (rowHeight, totalWidth, detailWidth, parentRowWidth, detailRowWidth, parentHeaderHeight, totalText, captions) =
            ValidateGroupedBounds(size, x, y, labelWidth, headingHeight, cells, slot => labels[slot].Bounds,
                (bounds, row) => Literal(bounds, row ? rowStyle : columnStyle));
        var measureLayouts = new ReportCrossTabMeasureLayout[2];
        for (int measure = 0; measure < measureLayouts.Length; measure++) {
            measureLayouts[measure] = new ReportCrossTabMeasureLayout(captions[measure], rowStyle, measureStyles[measure]!) {
                NumericDisplayPrecision = binding.Measures[measure].Operation == ReportCrossTabOperation.Average ? 2 : null
            };
        }

        var layout = new ReportCrossTabLayout(Points(labelWidth), Points(detailWidth), Points(headingHeight), Points(rowHeight),
            rowStyle, columnStyle, measureLayouts[0].Value, totalText, RepeatRowLabels: false,
            CellPadding: Points(CrossTabCellPaddingTwips)) {
            RowTotalsFirst = true,
            ColumnTotalsFirst = true,
            RowTotalWidth = Points(totalWidth),
            Hierarchy = new ReportCrossTabHierarchyLayout(Points(parentRowWidth), Points(detailRowWidth), Points(parentHeaderHeight), measureLayouts)
        };
        return new ReportCrossTabItem(new ReportRectangle(left, top, size.Width, size.Height),
            "Cross-tab " + binding.ObjectKey.ToString(CultureInfo.InvariantCulture), binding.Definition, layout);

        string Literal(ReportRectangle rectangle, ReportCrossTabCellStyle expected) {
            if (!literals.TryGetValue(rectangle, out var item) || item.Style != expected) {
                throw Unsupported("A grouped cross-tab label has a different position or style.");
            }
            return item.Text;
        }

        void ReadSummaryCell(CrystalRecordReader record) {
            var (cellX, cellY, width, height, row, column) = CrystalCrossTabRecords.ReadCell(record);
            Require(width > 2 * CrossTabCellPaddingTwips && height > 2 * CrossTabCellPaddingTwips && height % 2 == 0
                && row <= 2 && column <= 2 && !cells.ContainsKey((row, column)),
                "Grouped cross-tab summary cell geometry");
            cells.Add((row, column), (cellX, cellY, width, height));
            Require(CrystalCrossTabRecords.MatchesSummaryOptions(records.ReadRecord(0x00db, Schema), 2),
                "Grouped cross-tab summary cell options");
            int measureHeight = (height - 2 * CrossTabCellPaddingTwips) / 2;
            for (int measure = 0; measure < measureStyles.Length; measure++) {
                var bindingMeasure = binding.Measures[measure];
                var (field, style, bounds) = ReadCrossTabField(records, records.ReadRecord(0x00a1, Schema), bindingMeasure.Field.Type);
                string prefix = measure == 0 ? "Sum of " : "Avg of ";
                Require(field == (prefix + bindingMeasure.Field.Name, 2, bindingMeasure.Ordinal)
                    && bounds == CrossTabContent(cellX, cellY, width, height) with {
                        Top = Points(cellY + CrossTabCellPaddingTwips + measure * measureHeight),
                        Height = Points(measureHeight)
                    }
                    && (measureStyles[measure] is null || measureStyles[measure] == style),
                    "Grouped cross-tab measure field, style or padding");
                measureStyles[measure] = style;
            }
            Require(records.ReadRecord(0x00dc, Schema).Remaining == 0, "Grouped cross-tab summary cell boundary");
        }
    }

    internal sealed record GroupedLayout(int RowHeight, int TotalWidth, int DetailWidth,
        int ParentRowWidth, int DetailRowWidth, int ParentHeaderHeight, string Total, string[] Captions);

    internal static GroupedLayout ValidateGroupedBounds((double Width, double Height) size, int x, int y, int labelWidth,
        int headingHeight, IReadOnlyDictionary<(int Row, int Column), (int X, int Y, int Width, int Height)> cells,
        Func<int, ReportRectangle> heading, Func<ReportRectangle, bool, string> literal) {
        int rowHeight = cells[(0, 0)].Height;
        int totalWidth = cells[(0, 0)].Width;
        int detailWidth = cells[(0, 1)].Width;
        int gridX = x + labelWidth;
        int gridY = y + headingHeight;
        int parentHeaderHeight = headingHeight / 2;
        int detailHeaderHeight = headingHeight - parentHeaderHeight;
        int halfMeasureHeight = (rowHeight - 2 * CrossTabCellPaddingTwips) / 2;
        int parentRowWidth = LabelWidth(2);
        int detailRowWidth = LabelWidth(0);
        int measureLabelWidth = labelWidth - parentRowWidth - detailRowWidth;
        int measureX = x + parentRowWidth + detailRowWidth;
        Require(parentHeaderHeight > 2 * CrossTabCellPaddingTwips && parentHeaderHeight == detailHeaderHeight
            && measureLabelWidth > 2 * CrossTabCellPaddingTwips
            && size == (Points(labelWidth + totalWidth + 2 * detailWidth), Points(headingHeight + 3 * rowHeight)),
            "Grouped cross-tab frame extent");
        Require(cells.All(cell => cell.Value == (gridX + (cell.Key.Column == 0 ? 0 : totalWidth + (cell.Key.Column - 1) * detailWidth),
            gridY + cell.Key.Row * rowHeight, cell.Key.Column == 0 ? totalWidth : detailWidth, rowHeight)), "Grouped cross-tab cell placement");

        Require(heading(2) == CrossTabContent(x, gridY + rowHeight, parentRowWidth, 2 * rowHeight)
            && heading(0) == CrossTabContent(x + parentRowWidth, gridY + 2 * rowHeight, detailRowWidth, rowHeight)
            && heading(1) == CrossTabContent(gridX + totalWidth, y, 2 * detailWidth, parentHeaderHeight)
            && heading(3) == CrossTabContent(gridX + totalWidth + detailWidth, y + parentHeaderHeight, detailWidth, detailHeaderHeight),
            "Grouped cross-tab heading bounds");
        string totalText = literal(CrossTabContent(gridX, y, totalWidth, headingHeight), false);
        Require(totalText.Length != 0
            && literal(CrossTabContent(gridX + totalWidth, y + parentHeaderHeight, detailWidth, detailHeaderHeight), false) == totalText
            && literal(CrossTabContent(gridX + totalWidth + detailWidth, gridY, detailWidth, rowHeight) with { Height = 0 }, false) == totalText
            && literal(CrossTabContent(x, gridY, parentRowWidth + detailRowWidth, rowHeight), true) == totalText
            && literal(CrossTabContent(x + parentRowWidth, gridY + rowHeight, detailRowWidth, rowHeight), true) == totalText
            && literal(CrossTabContent(measureX, gridY + 2 * rowHeight, measureLabelWidth, rowHeight) with { Width = 0 }, true) == totalText,
            "Grouped cross-tab total labels");
        var captions = new string[2];
        for (int measure = 0; measure < captions.Length; measure++) {
            string caption = literal(MeasureBounds(gridY, measure), true);
            Require(caption.Length != 0 && literal(MeasureBounds(gridY + rowHeight, measure), true) == caption
                && literal(MeasureBounds(gridY + 2 * rowHeight, measure), true) == caption, "Grouped cross-tab measure labels");
            captions[measure] = caption;
        }
        return new GroupedLayout(rowHeight, totalWidth, detailWidth, parentRowWidth, detailRowWidth, parentHeaderHeight, totalText, captions);

        ReportRectangle MeasureBounds(int rowY, int measure) =>
            CrossTabContent(measureX, rowY, measureLabelWidth, rowHeight) with {
                Top = Points(rowY + CrossTabCellPaddingTwips + measure * halfMeasureHeight),
                Height = Points(halfMeasureHeight)
            };

        int LabelWidth(int slot) {
            double extent = Math.Round(heading(slot).Width * 20);
            Require(extent >= 0 && extent <= labelWidth, "Grouped cross-tab label width");
            return (int)extent + 2 * CrossTabCellPaddingTwips;
        }
    }
}
