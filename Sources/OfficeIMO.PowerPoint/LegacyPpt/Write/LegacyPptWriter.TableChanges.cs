using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        private const uint TableLineVisible = 1U << 3;

        /// <summary>Changed fill, margins, anchor or direction of a cell.</summary>
        internal sealed class TableCellChange {
            internal TableCellChange(int row, int column) {
                Row = row;
                Column = column;
            }

            internal int Row { get; }
            internal int Column { get; }
            internal ShapePropertyPatch Properties { get; } = new();
            internal bool ChangesFill { get; set; }

            /// <summary>Gets or sets whether the cell has a fill, which can be one that it does not state itself.</summary>
            internal bool IsFilled { get; set; }

            /// <summary>Gets or sets the changed left, top, right and bottom margins in EMUs.</summary>
            internal uint[]? Margins { get; set; }

            internal bool ChangesAnchor { get; set; }
            internal bool ChangesDirection { get; set; }

            /// <summary>Gets or sets the changed text alignment of a cell under a merged one, which has no text to state it.</summary>
            internal string? Alignment { get; set; }
        }

        /// <summary>A changed border on one side of a place in the grid.</summary>
        internal sealed class TableBorderChange {
            internal TableBorderChange(bool isHorizontal, int boundary, int place, OfficeBorderSide? border, ShapePropertyPatch properties) {
                IsHorizontal = isHorizontal;
                Boundary = boundary;
                Place = place;
                Border = border;
                Properties = properties;
            }

            internal bool IsHorizontal { get; }

            /// <summary>Gets the row or column the border lies in front of.</summary>
            internal int Boundary { get; }

            /// <summary>Gets the column or row the border runs along.</summary>
            internal int Place { get; }

            internal OfficeBorderSide? Border { get; }
            internal ShapePropertyPatch Properties { get; }
        }

        /// <summary>
        /// Changed shape properties. They go over the original ones, so that properties without a counterpart in the document
        /// model, and colors that refer to the color scheme, stay as they are unless they are what changed.
        /// </summary>
        internal sealed class ShapePropertyPatch {
            private readonly SortedDictionary<ushort, LegacyPptWriterFoptProperty?> _values = new();
            private readonly SortedDictionary<ushort, (uint Mask, uint Value)> _flags = new();
            private (ushort First, ushort Last)? _replaced;

            internal bool IsEmpty => _values.Count == 0 && _flags.Count == 0 && _replaced == null;

            /// <summary>Gets a text that is the same for patches that do the same.</summary>
            internal string Key => string.Join(";", _values.Select(pair => pair.Key + "=" + pair.Value?.Value + ":"
                    + (pair.Value?.ComplexData is { } data ? Convert.ToBase64String(data) : string.Empty)))
                + "|" + string.Join(";", _flags.Select(pair => pair.Key + "=" + pair.Value)) + "|" + _replaced;

            internal bool Changes(ushort id) => _values.ContainsKey(id);

            internal void Set(ushort id, LegacyPptWriterFoptProperty? property) => _values[id] = property;

            internal void SetFlags(ushort id, uint mask, uint value) {
                _flags.TryGetValue(id, out (uint Mask, uint Value) existing);
                _flags[id] = (existing.Mask | mask, existing.Value & ~mask | value & mask);
            }

            /// <summary>Removes the properties of this range before the new ones are set.</summary>
            internal void Replace(ushort first, ushort last) => _replaced = (first, last);

            /// <summary>Applies the changes to a property table of the shape and returns no bytes when nothing is left in it.</summary>
            /// <param name="record">The original table, or null for a shape that has no first one.</param>
            internal byte[] Apply(LegacyPptRecord? record) {
                List<LegacyPptWriterFoptProperty> properties = record == null ? new() : ReadFoptProperties(record).ToList();
                bool isFirst = record == null || record.Type == OfficeArtFopt;
                bool changes = properties.RemoveAll(property => _values.ContainsKey(property.PropertyId)
                    || _replaced is { } range && property.PropertyId >= range.First && property.PropertyId <= range.Last) > 0;
                if (isFirst) properties.AddRange(_values.Values.OfType<LegacyPptWriterFoptProperty>());
                foreach (KeyValuePair<ushort, (uint Mask, uint Value)> flag in _flags) {
                    uint original = properties.LastOrDefault(property => property.PropertyId == flag.Key)?.Value ?? 0U;
                    // What the other table states goes over the first one, so it must not repeat anything that changed.
                    if (!isFirst && (original & flag.Value.Mask) == 0U) continue;
                    properties.RemoveAll(property => property.PropertyId == flag.Key);
                    uint value = original & ~flag.Value.Mask | (isFirst ? flag.Value.Value : 0U);
                    if (isFirst || value != 0U) properties.Add(new LegacyPptWriterFoptProperty(flag.Key, value));
                    changes = true;
                }
                if (isFirst) return BuildFoptRecord(properties);
                return !changes ? record!.CopyRecordBytes()
                    : properties.Count == 0 ? Array.Empty<byte>() : BuildFoptRecord(properties, record!.Type);
            }
        }

        /// <summary>Finds what changed in the cells of a table whose rows, columns and merged cells are the same.</summary>
        internal static bool TryCompareTables(PowerPointTable before, PowerPointTable after, out List<TableCellChange> cells,
            out List<TableBorderChange> borders, out string? reason) {
            cells = new List<TableCellChange>();
            borders = new List<TableBorderChange>();
            if (!TryReadTableGrid(before, out TableGrid? oldGrid, out reason) || !TryReadTableGrid(after, out TableGrid? newGrid, out reason)) return false;
            if (oldGrid!.Cells.Count != newGrid!.Cells.Count || oldGrid.Edges.Count != newGrid.Edges.Count) {
                reason = "Its rows, columns or merged cells changed.";
                return false;
            }
            for (int index = 0; index < oldGrid.Cells.Count; index++) {
                TableGridCell oldCell = oldGrid.Cells[index], newCell = newGrid.Cells[index];
                if (!TryCompareTableCells(before, oldCell, after, newCell, out TableCellChange change, out string? cellReason)) {
                    reason = $"The cell in row {newCell.Row + 1}, column {newCell.Column + 1} has {cellReason}.";
                    return false;
                }
                for (int row = newCell.Row; row < newCell.EndRow; row++) {
                    for (int column = newCell.Column; column < newCell.EndColumn; column++) {
                        if (row == newCell.Row && column == newCell.Column) continue;
                        if (!CoveredOutlineMatches(before, after, newCell, row, column)) {
                            reason = $"A cell covered by the merged cell in row {newCell.Row + 1}, column {newCell.Column + 1} has a border of its own.";
                            return false;
                        }
                        AddCoveredCellChange(before, row, column, after, row, column, cells);
                    }
                }
                if (!change.Properties.IsEmpty) cells.Add(change);
            }
            for (int index = 0; index < oldGrid.Edges.Count; index++) {
                TableGridEdge oldEdge = oldGrid.Edges[index], newEdge = newGrid.Edges[index];
                bool firstChanged = !SameTableBorder(oldEdge.First, newEdge.First), secondChanged = !SameTableBorder(oldEdge.Second, newEdge.Second);
                if (!firstChanged && !secondChanged) continue;
                // One line serves the cells on both sides of it, so a border set on one of them is the border of both.
                if (firstChanged && secondChanged && !SameTableBorder(newEdge.First, newEdge.Second)) {
                    reason = "The cells on the two sides of a shared " + (newEdge.IsHorizontal ? "horizontal" : "vertical")
                        + " edge have different borders, and a binary table keeps only one of them.";
                    return false;
                }
                OfficeBorderSide? oldBorder = firstChanged ? oldEdge.First : oldEdge.Second;
                OfficeBorderSide? newBorder = firstChanged ? newEdge.First : newEdge.Second;
                if (!CanWriteTableBorder(newBorder) && oldBorder?.LineKind != newBorder?.LineKind) {
                    reason = "A binary table keeps double borders only in their closest form, and has no diagonal borders.";
                    return false;
                }
                borders.Add(new TableBorderChange(newEdge.IsHorizontal, newEdge.Boundary, newEdge.Place, newBorder,
                    CompareTableBorders(oldBorder, newBorder)));
            }
            reason = null;
            return true;
        }

        // A border between covered cells never shows, but one at the edge of the merged cell does.
        private static bool CoveredOutlineMatches(PowerPointTable before, PowerPointTable after, TableGridCell merged, int row, int column) {
            OfficeXmlNode oldCell = before.GetCell(row, column).Element.Child(A, "tcPr"), newCell = after.GetCell(row, column).Element.Child(A, "tcPr");
            OfficeXmlNode owner = merged.Cell.Element.Child(A, "tcPr");
            return (column > merged.Column || Matches("lnL")) && (row > merged.Row || Matches("lnT"))
                && (column < merged.EndColumn - 1 || Matches("lnR")) && (row < merged.EndRow - 1 || Matches("lnB"));

            bool Matches(string name) => BorderDigest(newCell, name) is var border && (border == BorderDigest(oldCell, name) || border == BorderDigest(owner, name));
        }

        /// <summary>
        /// Adds the changed formatting of a cell under a merged one. Nothing shows it and no shape has it, but the Open XML copy
        /// keeps it for when the merged cell is split.
        /// </summary>
        private static void AddCoveredCellChange(PowerPointTable before, int oldRow, int oldColumn, PowerPointTable after, int row, int column, List<TableCellChange> changes) {
            PowerPointTableCell oldCell = before.GetCell(oldRow, oldColumn), newCell = after.GetCell(row, column);
            if (!TryCompareTableCells(before, new TableGridCell(oldCell, oldRow, oldColumn, oldRow + 1, oldColumn + 1, default!),
                    after, new TableGridCell(newCell, row, column, row + 1, column + 1, default!), out TableCellChange change, out _)) return;
            string? alignment = Alignment(newCell);
            if (alignment != Alignment(oldCell)) change.Alignment = alignment;
            if (!change.Properties.IsEmpty || change.Alignment != null) changes.Add(change);

            static string? Alignment(PowerPointTableCell cell) => cell.Element.Child(A, "txBody").Child(A, "p").Child(A, "pPr").Attribute("algn");
        }

        // The fill, margins, alignment and text fit of a cell, without its borders.
        private static string CellFormat(OfficeXmlNode cell) {
            OfficeXmlNode properties = cell.Child(A, "tcPr"), body = cell.Child(A, "txBody").Child(A, "bodyPr");
            return string.Join("|", new[] { "marL", "marR", "marT", "marB", "anchor", "anchorCtr", "vert" }.Select(name => properties.Attribute(name))
                .Concat(new[] { TableCellFill(properties) }.Concat(LegacyPptProjectionFingerprint.TextFits.Select(name => body.Child(A, name)))
                    .Select(static part => part.Exists ? LegacyPptXml.Digest(part) : null)));
        }

        private static string BorderDigest(OfficeXmlNode properties, string name) {
            OfficeXmlNode line = properties.Child(A, name);
            return line.IsNone ? string.Empty : LegacyPptXml.Digest(line);
        }

        private static bool TryCompareTableCells(PowerPointTable before, TableGridCell oldCell, PowerPointTable after, TableGridCell newCell,
            out TableCellChange change, out string? reason) {
            change = new TableCellChange(newCell.Row, newCell.Column);
            ShapePropertyPatch patch = change.Properties;
            reason = null;
            OfficeXmlNode oldProperties = oldCell.Cell.Element.Child(A, "tcPr"), newProperties = newCell.Cell.Element.Child(A, "tcPr");
            bool directionChanged = oldProperties.Attribute("vert") != newProperties.Attribute("vert");
            if (directionChanged && newProperties.Attribute("vert") is not (null or "horz" or "vert" or "vert270")) {
                reason = "a text direction that a binary table does not have";
                return false;
            }
            if (oldProperties.Attribute("anchor") != newProperties.Attribute("anchor")
                && newProperties.Attribute("anchor") is not (null or "t" or "ctr" or "b")) {
                reason = "a text anchor that a binary table does not have";
                return false;
            }
            Dictionary<ushort, LegacyPptWriterFoptProperty> oldValues = ReadTableCellProperties(before, oldCell, 0U).ToDictionary(item => item.PropertyId);
            Dictionary<ushort, LegacyPptWriterFoptProperty> newValues = ReadTableCellProperties(after, newCell, 0U).ToDictionary(item => item.PropertyId);
            OfficeXmlNode oldFill = TableCellFill(oldProperties), newFill = TableCellFill(newProperties);
            if (oldFill.IsNone != newFill.IsNone || oldFill.Exists && LegacyPptXml.Digest(oldFill) != LegacyPptXml.Digest(newFill)) {
                if (newFill.Exists && !newFill.Is(A, "solidFill") && !newFill.Is(A, "noFill")
                    && (!newFill.Is(A, "gradFill") || newValues[0x0180].Value == 0U)) {
                    reason = "a fill that a binary table does not have";
                    return false;
                }
                change.ChangesFill = true;
                change.IsFilled = (newValues[0x01BF].Value & 0x10U) != 0U;
                const uint filled = 0x00100010U;
                patch.SetFlags(0x01BF, filled, newValues[0x01BF].Value);
                // A cell without a fill keeps the color it would have.
                if (change.IsFilled) {
                    patch.Replace(0x0180, 0x01BE);
                    foreach (LegacyPptWriterFoptProperty property in newValues.Values) {
                        if (property.PropertyId is >= 0x0180 and < 0x01BF) patch.Set(property.PropertyId, property);
                    }
                    patch.SetFlags(0x01BF, newValues[0x01BF].Value >> 16, newValues[0x01BF].Value);
                    patch.SetFlags(0x01BF, newValues[0x01BF].Value & 0xFFFF0000U, newValues[0x01BF].Value);
                }
            }
            bool marginsChanged = Enumerable.Range(0x0081, 4).Any(id => oldValues[(ushort)id].Value != newValues[(ushort)id].Value);
            if (marginsChanged) {
                change.Margins = Enumerable.Range(0x0081, 4).Select(id => newValues[(ushort)id].Value).ToArray();
                for (ushort id = 0x0081; id <= 0x0084; id++) patch.Set(id, newValues[id]);
                // The original cell can leave its margins to PowerPoint.
                patch.SetFlags(0x00BF, TextAutoMarginMasks, TextAutoMarginMasks & 0xFFFF0000U);
            }
            change.ChangesAnchor = oldValues[0x0087].Value != newValues[0x0087].Value;
            if (change.ChangesAnchor) patch.Set(0x0087, newValues[0x0087]);
            change.ChangesDirection = directionChanged;
            if (directionChanged) patch.Set(0x0088, newValues.TryGetValue(0x0088, out LegacyPptWriterFoptProperty? flow) ? flow : null);
            return true;
        }

        internal static OfficeXmlNode TableCellFill(OfficeXmlNode properties) {
            foreach (OfficeXmlNode child in properties.Children()) {
                if (child.NamespaceId == A && child.LocalName is "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill") return child;
            }
            return default;
        }

        private static bool SameTableBorder(OfficeBorderSide? left, OfficeBorderSide? right) {
            if (left?.IsVisible != true || right?.IsVisible != true) return left?.IsVisible == true == (right?.IsVisible == true);
            return CompareTableBorders(left, right).IsEmpty;
        }

        private static ShapePropertyPatch CompareTableBorders(OfficeBorderSide? before, OfficeBorderSide? after) {
            var patch = new ShapePropertyPatch();
            bool wasVisible = before?.IsVisible == true, isVisible = after?.IsVisible == true;
            if (wasVisible != isVisible) {
                patch.SetFlags(0x01FF, TableLineVisible | TableLineVisible << 16, isVisible ? TableLineVisible | TableLineVisible << 16 : TableLineVisible << 16);
            }
            if (!isVisible) return patch;
            // The color, width and dash of a line that did not show are not what the new border was compared with.
            Dictionary<ushort, LegacyPptWriterFoptProperty> oldValues = wasVisible
                ? ReadTableLineProperties(before).ToDictionary(item => item.PropertyId) : new Dictionary<ushort, LegacyPptWriterFoptProperty>();
            Dictionary<ushort, LegacyPptWriterFoptProperty> newValues = ReadTableLineProperties(after).ToDictionary(item => item.PropertyId);
            foreach (ushort id in new ushort[] { 0x01C0, 0x01C1, 0x01CB, 0x01CD, 0x01CE }) {
                newValues.TryGetValue(id, out LegacyPptWriterFoptProperty? value);
                oldValues.TryGetValue(id, out LegacyPptWriterFoptProperty? original);
                if (!wasVisible || original?.Value != value?.Value) patch.Set(id, value);
                // A new color also replaces the ways later versions and patterned lines state one.
                if (id == 0x01C0 && (!wasVisible || original?.Value != value?.Value)) patch.Replace(0x01C2, 0x01CA);
            }
            return patch;
        }
    }
}
