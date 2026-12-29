using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Removes overwritten comments that are not themselves part of the moved source.</summary>
        internal void RemoveRangeMoveDestinationComments(
            ExcelReference source,
            int firstRow,
            int firstColumn,
            int lastRow,
            int lastColumn) {
            bool legacyChanged = false;
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(this);
            ExcelPartRef notes = worksheet.FirstPartOfKind(ExcelPartKind.WorksheetComments);
            foreach (OfficeXmlNode comment in notes.Root.Child(spreadsheet, "commentList").Children(spreadsheet, "comment").ToList()) {
                if (!TryGetDestinationOnlyCommentCell(
                        comment.Attribute("ref"),
                        source,
                        firstRow,
                        firstColumn,
                        lastRow,
                        lastColumn,
                        out int row,
                        out int column)) continue;
                comment.Remove();
                RemoveCommentVmlShape(row, column);
                legacyChanged = true;
            }
            if (legacyChanged) notes.SaveRoot();

            foreach (ExcelPartRef part in worksheet.PartsOfKind(ExcelPartKind.ThreadedComments).ToList()) {
                OfficeXmlNode threaded = part.Root;
                bool changed = false;
                foreach (OfficeXmlNode comment in ThreadedChildren(threaded, "threadedComment").ToList()) {
                    if (!TryGetDestinationOnlyCommentCell(
                            comment.Attribute("ref"),
                            source,
                            firstRow,
                            firstColumn,
                            lastRow,
                            lastColumn,
                            out _,
                            out _)) continue;
                    comment.Remove();
                    changed = true;
                }
                if (!changed) continue;
                if (ThreadedChildren(threaded, "threadedComment").Any()) part.SaveRoot();
                else worksheet.DeletePart(part);
            }

            CleanupCommentArtifacts();
        }

        /// <summary>Remaps legacy note shapes alongside comment references during range mutations.</summary>
        internal void RemapMutationCommentVml(Func<ExcelReference, ExcelReference?> transform) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode comments = ExcelPartRef.WorksheetForMetadata(this).FirstPartOfKind(ExcelPartKind.WorksheetComments)
                .Root.Child(spreadsheet, "commentList");
            if (comments.IsNone) return;

            var removed = new List<(int Row, int Col)>();
            var moved = new List<((int Row, int Col) OldCell, (int Row, int Col) NewCell)>();
            foreach (OfficeXmlNode comment in comments.Children(spreadsheet, "comment")) {
                if (comment.Attribute("ref") is not string value
                    || !ExcelReference.TryParse(value, out ExcelReference? reference)) continue;
                ExcelReference? mapped = transform(reference!);
                var oldCell = (reference!.Start.Row, reference.Start.Column);
                if (mapped == null) {
                    removed.Add(oldCell);
                } else if (mapped.Start.Row != oldCell.Row || mapped.Start.Column != oldCell.Column) {
                    moved.Add((oldCell, (mapped.Start.Row, mapped.Start.Column)));
                }
            }

            if (removed.Count > 0 || moved.Count > 0) {
                RemapCommentVmlShapes(removed, moved);
            }
        }

        private void ValidateRangeMoveCommentVmlAnchors(
            ExcelReference source,
            ExcelReference destination,
            MutationPlanScanBudget? budget) {
            if (HasNotesIn(source) || HasNotesIn(destination)) RequireReadableCommentDrawing();
            XElement? root = ReadCommentVmlForRangeMutation()?.Root;
            if (root == null) return;
            XNamespace v = XNamespace.Get("urn:schemas-microsoft-com:vml");
            XNamespace x = XNamespace.Get("urn:schemas-microsoft-com:office:excel");
            int rowDelta = destination.Start.Row - source.Start.Row;
            int columnDelta = destination.Start.Column - source.Start.Column;
            foreach (XElement shape in root.Elements(v + "shape")) {
                budget?.Consume();
                XElement? clientData = shape.Element(x + "ClientData");
                if (clientData == null
                    || GetVmlAnchorPlacement(clientData, x) == VmlAnchorPlacement.Absolute
                    || !TryParseVmlCoordinate(clientData.Element(x + "Row")?.Value, out int zeroBasedRow)
                    || !TryParseVmlCoordinate(clientData.Element(x + "Column")?.Value, out int zeroBasedColumn)
                    || !source.Contains(zeroBasedRow + 1, zeroBasedColumn + 1)
                    || !TryParseVmlAnchor(clientData.Element(x + "Anchor"), out int[] values)) {
                    continue;
                }
                if ((long)values[0] + columnDelta < 0
                    || (long)values[4] + columnDelta < 0
                    || (long)values[2] + rowDelta < 0
                    || (long)values[6] + rowDelta < 0
                    || (long)values[0] + columnDelta >= ExcelA1.MaxColumns
                    || (long)values[4] + columnDelta >= ExcelA1.MaxColumns
                    || (long)values[2] + rowDelta >= ExcelA1.MaxRows
                    || (long)values[6] + rowDelta >= ExcelA1.MaxRows) {
                    throw new InvalidOperationException(
                        "Range move would place a legacy comment VML anchor outside worksheet limits.");
                }
            }
        }

        private static bool TryGetDestinationOnlyCommentCell(
            string? referenceText,
            ExcelReference source,
            int firstRow,
            int firstColumn,
            int lastRow,
            int lastColumn,
            out int row,
            out int column) {
            row = column = 0;
            if (!ExcelReference.TryParse(referenceText, out ExcelReference? reference)) return false;
            row = reference!.Start.Row;
            column = reference.Start.Column;
            return row >= firstRow
                && row <= lastRow
                && column >= firstColumn
                && column <= lastColumn
                && !source.Contains(row, column);
        }
    }
}
