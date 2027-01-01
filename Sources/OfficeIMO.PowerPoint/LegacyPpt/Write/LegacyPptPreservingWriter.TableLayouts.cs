using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using System.Xml.Linq;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptPreservingWriter {
        private const ushort TableRowHeights = 0x03A0;

        /// <summary>
        /// Writes a table with other rows, columns, sizes or merged cells. The shapes of its cells and lines stay where they
        /// can, new ones start as a copy of what they resemble, and all of them get their place in a new grid in master units.
        /// </summary>
        private static bool TryAddTableLayoutEdit(TableEditContext context, LegacyPptShape shape, LegacyPptRecord slideRecord, PowerPointTable original,
            LegacyPptProjectedShape current, LegacyPptBounds bounds, TableCopyEdit copy, out string? reason) {
            LegacyPptTable source = shape.Table!;
            var table = (PowerPointTable)current.Shape;
            OfficeXmlNode before = LegacyPptWriter.TableElementForWrite(context.Original.View.Resolve(current.Part.Name, original.XmlElement));
            OfficeXmlNode after = LegacyPptWriter.TableElementForWrite(current.Element);
            Dictionary<(int, int), LegacyPptTableCell> sources = source.Cells.ToDictionary(cell => (cell.Row, cell.Column));
            if (!LegacyPptWriter.TryCompareTableLayouts(original, table, bounds.Width, bounds.Height, CanBeModel, out LegacyPptWriter.TableLayout? layout, out string? problem)) {
                reason = "its changed rows, columns or cells cannot be written (" + problem?.TrimEnd('.') + ")";
                return false;
            }
            Dictionary<uint, LegacyPptRecord> records = ReadShapeContainers(slideRecord);
            uint[] originalIds = source.Cells.Select(cell => cell.SourceShape.ShapeId).Concat(shape.Children.Where(LegacyPptTable.IsGridLine).Select(line => line.ShapeId)).ToArray();
            if (originalIds.Distinct().Count() != shape.Children.Count || originalIds.Any(id => !records.TryGetValue(id, out LegacyPptRecord? record) || FindChildAnchor(record) == null)) {
                reason = "its original shapes are not only cells and borders";
                return false;
            }
            GrowRows(original, table, layout!);
            int[] columns = Boundaries(0, layout!.ColumnWidths), rows = Boundaries(0, layout.RowHeights);

            // Every original shape is used once. Others take the identifiers of shapes that are gone before they get new ones.
            uint? drawingId = slideRecord.DescendantsAndSelf().FirstOrDefault(record => record.Type == OfficeArtDgForLayout)?.Instance;
            var drawn = new List<(LegacyPptRecord? Record, uint ShapeId, LegacyPptWriter.ShapePropertyPatch? Properties, TextPatch? Text,
                LegacyPptWriter.TableBorderChange? Border, int Left, int Top, int Right, int Bottom)>();
            foreach (LegacyPptWriter.TableLayoutCell cell in layout.Cells) {
                LegacyPptTableCell from = sources[(cell.SourceRow, cell.SourceColumn)];
                if (ChangesTextFit(before, from, after, cell.Row, cell.Column, cell.IsNew)) {
                    reason = TextFitReason;
                    return false;
                }
                if (!TryCompareCellText(context, from, before, after, table, cell.Row, cell.Column, out TextPatch? text, out problem)) {
                    reason = $"the text in row {cell.Row + 1}, column {cell.Column + 1} cannot be changed, because {problem}";
                    return false;
                }
                if (text != null) copy.Texts.Add((cell.Row, cell.Column));
                if (!cell.Change.Properties.IsEmpty) copy.Cells.Add(cell.Change);
                drawn.Add((records[from.SourceShape.ShapeId], cell.IsNew ? 0U : from.SourceShape.ShapeId, cell.Change.Properties, text, null,
                    columns[cell.Column], rows[cell.Row], columns[cell.EndColumn], rows[cell.EndRow]));
            }
            int[] oldColumns = Boundaries(source.Cells.Min(cell => cell.SourceShape.Bounds.Left), source.ColumnWidths);
            int[] oldRows = Boundaries(source.Cells.Min(cell => cell.SourceShape.Bounds.Top), source.RowHeights);
            bool hasOutlines = !source.HasExplicitGridLines && source.Cells.Any(cell => cell.SourceShape.LineColor != null);
            var usedLines = new HashSet<uint>();
            // A row or column that merged cells cover completely shows only in where the lines along it end.
            HashSet<int> columnEnds = new HashSet<int>(layout.Cells.Select(cell => cell.Column)), rowEnds = new HashSet<int>(layout.Cells.Select(cell => cell.Row));
            (uint Line, string Key, bool IsHorizontal, int Boundary, int End) previous = default;
            foreach (LegacyPptWriter.TableLayoutLine item in layout.Lines) {
                LegacyPptWriter.TableBorderChange border = item.Border;
                if (hasOutlines) {
                    // A new cell that states no border gets the outline of the cell it is a copy of.
                    if (border.Properties.IsEmpty || item.IsNew && border.Border == null) continue;
                    reason = "its borders are the outlines of its cells, which cannot be changed one by one";
                    return false;
                }
                LegacyPptShape? line = item.Source is not { } place ? null : LegacyPptTable.FindLine(shape.Children, place.IsHorizontal,
                    place.IsHorizontal ? oldRows[place.Boundary] : oldColumns[place.Boundary], place.IsHorizontal ? oldColumns[place.Place] : oldRows[place.Place]);
                if (line == null && border.Border?.IsVisible != true) continue;
                int end = border.IsHorizontal ? columns[border.Place + 1] : rows[border.Place + 1];
                // One line runs along all neighbors with the same border.
                (uint, string, bool, int, int) same = (line?.ShapeId ?? 0U, line != null ? border.Properties.Key : border.Border.ToString() ?? string.Empty,
                    border.IsHorizontal, border.Boundary, border.Place);
                if (drawn[drawn.Count - 1].Text == null && previous == same && (border.IsHorizontal ? columnEnds : rowEnds).Contains(border.Place) && (line != null || Equals(drawn[drawn.Count - 1].Border?.Border, border.Border))) {
                    var longer = drawn[drawn.Count - 1];
                    if (border.IsHorizontal) longer.Right = end;
                    else longer.Bottom = end;
                    drawn[drawn.Count - 1] = longer;
                } else {
                    int left = columns[border.IsHorizontal ? border.Place : border.Boundary], top = rows[border.IsHorizontal ? border.Boundary : border.Place];
                    drawn.Add((line == null ? null : records[line.ShapeId], line != null && usedLines.Add(line.ShapeId) ? line.ShapeId : 0U, border.Properties, null, border,
                        left, top, border.IsHorizontal ? end : left, border.IsHorizontal ? top : end));
                }
                previous = (same.Item1, same.Item2, same.Item3, same.Item4, border.Place + 1);
            }
            // Without borders, nothing shows a column or row that merged cells cover completely.
            foreach (int column in Enumerable.Range(1, columns.Length - 2).Where(column => !drawn.Any(item => item.Left == columns[column] || item.Right == columns[column]))) {
                AddHiddenLine(isHorizontal: true, column, columns[column - 1], rows[0], columns[column], rows[0]);
            }
            foreach (int row in Enumerable.Range(1, rows.Length - 2).Where(row => !drawn.Any(item => item.Top == rows[row] || item.Bottom == rows[row]))) {
                AddHiddenLine(isHorizontal: false, row, columns[0], rows[row - 1], columns[0], rows[row]);
            }

            var free = new Queue<uint>(originalIds.Except(drawn.Select(item => item.ShapeId)));
            var shapes = new List<byte[]>(drawn.Count);
            foreach (var item in drawn) {
                uint shapeId = item.ShapeId;
                if (shapeId == 0U && free.Count > 0) shapeId = free.Dequeue();
                else if (shapeId == 0U && !context.ShapeIds.TryAllocate(drawingId, slideRecord, out shapeId)) {
                    reason = "its slide has no room for more cells and border lines";
                    return false;
                }
                if (item.Record == null) {
                    shapes.Add(LegacyPptWriter.BuildTableGridLineRecord(shapeId, item.Border!.Border, item.Left, item.Top, item.Right - item.Left, item.Bottom - item.Top));
                    continue;
                }
                var edit = new ProjectedShapeEdit(bounds: null, interactions: null, rewriteAnimation: false, animation: null, rewritePlaceholder: false, placeholder: null) {
                    Properties = item.Properties?.IsEmpty == false ? item.Properties : null,
                    TextPatch = item.Text
                };
                byte[] bytes = item.Record.CopyRecordBytes();
                if ((edit.Properties != null || edit.TextPatch != null) && !TryRewriteShapeContainer(item.Record, edit, anchorUsesEmus: false, out bytes)) {
                    reason = "its original cells or borders are damaged";
                    return false;
                }
                shapes.Add(PlaceTableShape(ReadRecord(bytes), shapeId, isCopy: shapeId != item.ShapeId, item.Left, item.Top, item.Right, item.Bottom));
            }
            if (free.Count > 0 && drawingId != null) context.ShapeIds.Release(drawingId.Value, free.Count);
            copy.Borders.AddRange(layout.Borders);
            copy.Cells.AddRange(layout.CoveredCells);
            copy.Layout = layout;
            copy.Shapes = shapes;
            copy.Bounds = new LegacyPptBounds(bounds.Left, bounds.Top, columns[columns.Length - 1], rows[rows.Length - 1]);
            reason = null;
            return true;

            void AddHiddenLine(bool isHorizontal, int end, int left, int top, int right, int bottom) =>
                drawn.Add((null, 0U, null, null, new LegacyPptWriter.TableBorderChange(isHorizontal, 0, end - 1, null, new LegacyPptWriter.ShapePropertyPatch()), left, top, right, bottom));

            bool CanBeModel(int row, int column) => sources.TryGetValue((row, column), out LegacyPptTableCell? cell) && LegacyPptShapeProjection.CanEditText(cell.SourceShape.TextBody)
                && LegacyPptShapeProjection.CanEditTextInteractions(cell.SourceShape.TextBody.Interactions, context.ProjectionMap.ProjectableSoundIds);
        }

        /// <summary>Makes rows as high as their text needs, unless they were as low as they are for the same text before.</summary>
        private static void GrowRows(PowerPointTable original, PowerPointTable table, LegacyPptWriter.TableLayout layout) {
            double[] before = PowerPointSlideImageRenderer.MeasureTableRowGrowth(original, original.Width.ToPoints(), original.Height.ToPoints());
            double[] after = PowerPointSlideImageRenderer.MeasureTableRowGrowth(table, layout.ColumnWidths.Sum() / 8D, layout.RowHeights.Sum() / 8D);
            for (int row = 0; row < after.Length; row++) {
                double more = after[row] - (layout.NewRows[row] ? 0D : before[layout.RowSources[row]]);
                if (more > 0.01D) layout.RowHeights[row] = checked(layout.RowHeights[row] + (int)Math.Ceiling(more + 1D) * 8);
            }
        }

        private static byte[] PlaceTableShape(LegacyPptRecord shape, uint shapeId, bool isCopy, int left, int top, int right, int bottom) =>
            BuildRecord(shape.Version, shape.Instance, shape.Type, Concat(shape.Children.Select(child => {
                byte[] bytes = child.CopyRecordBytes();
                if (child.Type == OfficeArtFsp) {
                    WriteUInt32(bytes, 8, shapeId);
                } else if (child.Type == OfficeArtChildAnchor && child.PayloadLength == 16) {
                    WriteInt32(bytes, 8, left);
                    WriteInt32(bytes, 12, top);
                    WriteInt32(bytes, 16, right);
                    WriteInt32(bytes, 20, bottom);
                } else if (child.Type is OfficeArtFopt or OfficeArtTertiaryFopt) {
                    // The cell's own Open XML copy has a checksum of its place.
                    bytes = LegacyPptWriter.RewriteComplexProperty(child, OfficeCopy, static _ => null);
                    if (isCopy && child.Type == OfficeArtFopt) bytes = LegacyPptWriter.ReplaceTextId(ReadRecord(bytes), shapeId);
                }
                return bytes;
            })));

        /// <summary>Puts the new shapes of a table into its group, whose units become those of the slide.</summary>
        private static byte[] BuildTableLayout(LegacyPptRecord table, LegacyPptRecord group, TableCopyEdit edit) {
            LegacyPptWriter.TableLayout layout = edit.Layout!;
            byte[] descriptor = BuildRecord(group.Version, group.Instance, group.Type, Concat(group.Children.Select(child => {
                byte[] bytes = child.CopyRecordBytes();
                if (child.Type == OfficeArtFspgr) {
                    WriteInt32(bytes, 8, 0);
                    WriteInt32(bytes, 12, 0);
                    WriteInt32(bytes, 16, layout.ColumnWidths.Sum());
                    WriteInt32(bytes, 20, layout.RowHeights.Sum());
                } else if (child.Type is OfficeArtFopt or OfficeArtTertiaryFopt) {
                    bytes = LegacyPptWriter.RewriteComplexProperty(child, TableRowHeights, _ => LegacyPptWriter.BuildTableRowHeights(layout.RowHeights));
                }
                return bytes;
            })));
            return BuildRecord(table.Version, table.Instance, table.Type, Concat(new[] { descriptor }.Concat(edit.Shapes!)));
        }

        private sealed partial class TableCopyEdit {
            /// <summary>Gets or sets the new rows, columns and merged cells, or null when all of them stay.</summary>
            internal LegacyPptWriter.TableLayout? Layout { get; set; }

            /// <summary>Gets or sets all shapes of the table in the new layout.</summary>
            internal List<byte[]>? Shapes { get; set; }

            /// <summary>Gives the copy the new rows, columns and merged cells, with the cells they come from.</summary>
            private bool TryApplyLayout(XElement table, LegacyPptWriter.TableLayout layout) {
                XElement? grid = table.Element(DrawingNamespace + "tblGrid");
                XElement[] columns = grid?.Elements(DrawingNamespace + "gridCol").ToArray() ?? Array.Empty<XElement>(), rows = table.Elements(DrawingNamespace + "tr").ToArray();
                if (grid == null || rows.Length != layout.OriginalRows || columns.Length != layout.OriginalColumns
                    || rows.Any(row => row.Elements(DrawingNamespace + "tc").Count() != columns.Length)) return false;
                Dictionary<(int, int), LegacyPptWriter.TableLayoutCell> cells = layout.Cells.ToDictionary(cell => (cell.Row, cell.Column));
                var newColumns = new List<XElement>();
                for (int column = 0; column < layout.ColumnSources.Length; column++) {
                    newColumns.Add(CopyPart(columns[layout.ColumnSources[column]], layout.NewColumns[column], "w", layout.ColumnWidths[column]));
                }
                var newRows = new List<XElement>();
                for (int row = 0; row < layout.RowSources.Length; row++) {
                    XElement from = rows[layout.RowSources[row]], copy = CopyPart(from, layout.NewRows[row], "h", layout.RowHeights[row]);
                    XElement[] old = copy.Elements(DrawingNamespace + "tc").ToArray();
                    var newCells = new List<XElement>();
                    for (int column = 0; column < layout.ColumnSources.Length; column++) {
                        bool shows = cells.TryGetValue((row, column), out LegacyPptWriter.TableLayoutCell? cell);
                        var target = new XElement(shows
                            ? rows[cell!.SourceRow].Elements(DrawingNamespace + "tc").ElementAt(cell.SourceColumn) : old[layout.ColumnSources[column]]);
                        OfficeXmlNode current = LegacyPptWriter.TableCellForWrite(_table, row, column);
                        foreach (string name in new[] { "rowSpan", "gridSpan", "hMerge", "vMerge" }) target.SetAttributeValue(name, current.Attribute(name));
                        // The text of a covered cell does not show, and the shapes have none.
                        if (!shows && target.Element(DrawingNamespace + "txBody") is { } body) {
                            body.Elements(DrawingNamespace + "p").Remove();
                            body.Add(new XElement(DrawingNamespace + "p"));
                        }
                        newCells.Add(target);
                    }
                    foreach (XElement cell in old) cell.Remove();
                    copy.AddFirst(newCells);
                    newRows.Add(copy);
                }
                foreach (XElement column in columns) column.Remove();
                grid.AddFirst(newColumns);
                rows[0].AddBeforeSelf(newRows);
                foreach (XElement row in rows) row.Remove();
                return true;
            }

            private static XElement CopyPart(XElement source, bool isNew, string attribute, int size) {
                var copy = new XElement(source);
                copy.SetAttributeValue(attribute, Format(ToEmus(size)));
                // Its extension holds the identifier of the row or column.
                if (isNew) copy.Elements(DrawingNamespace + "extLst").Remove();
                return copy;
            }
        }
    }
}
