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
        int rowRole = 0, columnRole = 0;
        CrystalCrossTabRecords.ReadBody(records, _token, (tag, schema, record) => {
            Require(schema == Schema, "Grouped cross-tab print record schema");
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
                case 0x00ce:
                    ReadGroupedCrossTabAxis(record, binding.Columns, columnRole++, row: false);
                    break;
                case 0x00d2:
                    ReadGroupedCrossTabAxis(record, binding.Rows, rowRole++, row: true);
                    break;
                case 0x00e5:
                    // The program already bound this axis to its separately qualified group formula.
                    break;
                case 0x00cf: case 0x00d3: case 0x00d8: case 0x00df: case 0x00e0: case 0x00e6: case 0x017f:
                    Require(record.Remaining == 0, "Grouped cross-tab print boundary");
                    break;
                case 0x017e:
                    Require(record.Matches([0, 0, 0, 0]), "Additional grouped cross-tab members");
                    break;
                default:
                    throw Unsupported($"Grouped cross-tab print record {tag:x4} is outside the positioned layout profile.");
            }
        });
        Require(labels.Count == 4 && literals.Count == 12 && cells.Count == 9 && rowRole == 3 && columnRole == 3,
            "Incomplete grouped cross-tab grid prototype");
        int rowHeight = cells[(0, 0)].Height;
        int totalWidth = cells[(0, 0)].Width;
        int detailWidth = cells[(0, 1)].Width;
        int gridX = x + labelWidth;
        int gridY = y + headingHeight;
        int parentHeaderHeight = headingHeight / 2;
        int detailHeaderHeight = headingHeight - parentHeaderHeight;
        int halfMeasureHeight = (rowHeight - 2 * CrossTabCellPaddingTwips) / 2;
        int parentRowWidth = checked((int)Math.Round(labels[2].Bounds.Width * 20)) + 2 * CrossTabCellPaddingTwips;
        int detailRowWidth = checked((int)Math.Round(labels[0].Bounds.Width * 20)) + 2 * CrossTabCellPaddingTwips;
        int measureLabelWidth = labelWidth - parentRowWidth - detailRowWidth;
        int measureX = x + parentRowWidth + detailRowWidth;
        Require(parentHeaderHeight > 2 * CrossTabCellPaddingTwips && parentHeaderHeight == detailHeaderHeight
            && measureLabelWidth > 2 * CrossTabCellPaddingTwips
            && size == (Points(labelWidth + totalWidth + 2 * detailWidth), Points(headingHeight + 3 * rowHeight)),
            "Grouped cross-tab frame extent");
        Require(cells.All(cell => cell.Value == (gridX + (cell.Key.Column == 0 ? 0 : totalWidth + (cell.Key.Column - 1) * detailWidth),
            gridY + cell.Key.Row * rowHeight, cell.Key.Column == 0 ? totalWidth : detailWidth, rowHeight)), "Grouped cross-tab cell placement");

        var rowStyle = labels[2].Style;
        var columnStyle = labels[1].Style;
        Require(labels[2].Bounds == CrossTabContent(x, gridY + rowHeight, parentRowWidth, 2 * rowHeight)
            && labels[0] == (rowStyle, CrossTabContent(x + parentRowWidth, gridY + 2 * rowHeight, detailRowWidth, rowHeight))
            && labels[1].Bounds == CrossTabContent(gridX + totalWidth, y, 2 * detailWidth, parentHeaderHeight)
            && labels[3] == (columnStyle, CrossTabContent(gridX + totalWidth + detailWidth, y + parentHeaderHeight, detailWidth, detailHeaderHeight)),
            "Grouped cross-tab heading bounds");
        string totalText = Literal(CrossTabContent(gridX, y, totalWidth, headingHeight), columnStyle);
        Require(totalText.Length != 0
            && Literal(CrossTabContent(gridX + totalWidth, y + parentHeaderHeight, detailWidth, detailHeaderHeight), columnStyle) == totalText
            && Literal(CrossTabContent(gridX + totalWidth + detailWidth, gridY, detailWidth, rowHeight) with { Height = 0 }, columnStyle) == totalText
            && Literal(CrossTabContent(x, gridY, parentRowWidth + detailRowWidth, rowHeight), rowStyle) == totalText
            && Literal(CrossTabContent(x + parentRowWidth, gridY + rowHeight, detailRowWidth, rowHeight), rowStyle) == totalText
            && Literal(CrossTabContent(measureX, gridY + 2 * rowHeight, measureLabelWidth, rowHeight) with { Width = 0 }, rowStyle) == totalText,
            "Grouped cross-tab total labels");
        var measureLayouts = new ReportCrossTabMeasureLayout[2];
        for (int measure = 0; measure < measureLayouts.Length; measure++) {
            string caption = Literal(MeasureBounds(gridY, measure), rowStyle);
            Require(caption.Length != 0 && Literal(MeasureBounds(gridY + rowHeight, measure), rowStyle) == caption
                && Literal(MeasureBounds(gridY + 2 * rowHeight, measure), rowStyle) == caption, "Grouped cross-tab measure labels");
            measureLayouts[measure] = new ReportCrossTabMeasureLayout(caption, rowStyle, measureStyles[measure]!) {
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

        ReportRectangle MeasureBounds(int rowY, int measure) =>
            CrossTabContent(measureX, rowY, measureLabelWidth, rowHeight) with {
                Top = Points(rowY + CrossTabCellPaddingTwips + measure * halfMeasureHeight),
                Height = Points(halfMeasureHeight)
            };

        string Literal(ReportRectangle rectangle, ReportCrossTabCellStyle expected) {
            if (!literals.TryGetValue(rectangle, out var item) || item.Style != expected) {
                throw Unsupported("A grouped cross-tab label has a different position or style.");
            }
            return item.Text;
        }

        void ReadSummaryCell(CrystalRecordReader record) {
            var geometry = record.ReadRecord(0x00d6, Schema);
            Require(record.Remaining == 0 && geometry.ReadInt32() == 100 && geometry.ReadInt32() == 100, "Grouped cross-tab summary scale");
            int cellX = geometry.ReadUInt16(), cellY = geometry.ReadUInt16();
            int width = geometry.ReadUInt16(), height = geometry.ReadUInt16();
            int row = geometry.ReadUInt16(), column = geometry.ReadUInt16();
            Require(width > 2 * CrossTabCellPaddingTwips && height > 2 * CrossTabCellPaddingTwips && height % 2 == 0
                && row <= 2 && column <= 2 && geometry.Remaining == 0 && !cells.ContainsKey((row, column)),
                "Grouped cross-tab summary cell geometry");
            cells.Add((row, column), (cellX, cellY, width, height));
            Require(records.ReadRecord(0x00db, Schema).Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, 2, 0, 2, 0, 1, 0]),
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

    private void ReadGroupedCrossTabAxis(CrystalRecordReader wrapper, IReadOnlyList<CrystalCrossTabAxisBinding> axes, int role, bool row) {
        Require(role < 3, "Duplicate grouped cross-tab axis prototype");
        var definition = wrapper.ReadRecord(row ? (ushort)0x00cd : (ushort)0x00cc, Schema);
        var layout = definition.ReadRecord(0x00cb, Schema);
        Require(wrapper.ReadUInt16() == (row ? 2 : 0) && wrapper.Remaining == 0 && definition.Remaining == 0
            && layout.ReadSignedInt32() == -1, "Grouped cross-tab axis prototype framing");
        layout.Skip(16); // Cached prototype geometry. Placed objects supply the dimensions of the grid.
        Require(layout.Consume([0, 1, role == 2 ? (byte)1 : (byte)0, 0, role == 0 ? (byte)0 : (byte)1, 0, 1]),
            "Grouped cross-tab axis prototype options");
        string? expectedName = role == 0 ? string.Empty : axes[role - 1].Field.Name;
        if (!row && role == 2) expectedName += "1"; // The same declared date field supplies both intervals.
        Require(ReadString(layout) == expectedName && layout.Remaining == 0, "Grouped cross-tab axis prototype field");
    }
}
