using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Remaps zero-based worksheet AutoFilter criteria through a complete-column edit.</summary>
        internal void RemapWorksheetAutoFilterColumns(int firstColumn, int count, bool deleting) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode autoFilter = WorksheetMetadataRoot.Child(spreadsheet, "autoFilter");
            if (autoFilter.Attribute("ref") is not string filterReference
                || !ExcelReference.TryParse(filterReference, out ExcelReference? parsed)) return;
            parsed!.GetBounds(out _, out int filterFirstColumn, out _, out int filterLastColumn);
            int lastDeletedColumn = firstColumn + count - 1;
            if (!deleting) {
                if (firstColumn <= filterFirstColumn || firstColumn > filterLastColumn) return;
                uint insertionOffset = checked((uint)(firstColumn - filterFirstColumn));
                foreach (OfficeXmlNode column in autoFilter.Children(spreadsheet, "filterColumn")) {
                    if (ReadLayoutUInt32(column, "colId") is uint id && id >= insertionOffset) {
                        column.SetUInt32Attribute("colId", id + checked((uint)count));
                    }
                }
                return;
            }

            int overlapStart = Math.Max(firstColumn, filterFirstColumn);
            int overlapEnd = Math.Min(lastDeletedColumn, filterLastColumn);
            if (overlapStart > overlapEnd) return;
            uint removedStart = checked((uint)(overlapStart - filterFirstColumn));
            uint removedEnd = checked((uint)(overlapEnd - filterFirstColumn));
            uint removedCount = removedEnd - removedStart + 1U;
            OfficeXmlNode filterColumn = autoFilter.Child(spreadsheet, "filterColumn");
            while (filterColumn.Exists) {
                OfficeXmlNode next = filterColumn.NextSiblingNamed(spreadsheet, "filterColumn");
                uint id = ReadLayoutUInt32(filterColumn, "colId") ?? uint.MaxValue;
                if (id >= removedStart && id <= removedEnd) filterColumn.Remove();
                else if (id > removedEnd) filterColumn.SetUInt32Attribute("colId", id - removedCount);
                filterColumn = next;
            }
        }

        private void RemapColumnPageBreaks(int firstColumn, int count, bool deleting) {
            int lastDeletedColumn = firstColumn + count - 1;
            foreach (ColumnBreaks columnBreaks in WorksheetRoot.MetadataDescendants<ColumnBreaks>().ToList()) {
                bool changed = false;
                foreach (Break pageBreak in columnBreaks.Elements<Break>().ToList()) {
                    if (pageBreak.Id?.Value is not uint columnId || columnId == 0U || columnId > ExcelA1.MaxColumns) continue;
                    int column = checked((int)columnId);
                    if (deleting && column >= firstColumn && column <= lastDeletedColumn) {
                        pageBreak.Remove();
                        changed = true;
                    } else if (column >= firstColumn) {
                        pageBreak.Id = checked((uint)(deleting ? column - count : column + count));
                        changed = true;
                    }
                }
                if (!changed) continue;
                uint breakCount = (uint)columnBreaks.Elements<Break>().Count();
                if (breakCount == 0U) {
                    columnBreaks.Remove();
                } else {
                    columnBreaks.Count = breakCount;
                    columnBreaks.ManualBreakCount = (uint)columnBreaks.Elements<Break>()
                        .Count(pageBreak => pageBreak.ManualPageBreak?.Value == true);
                }
            }
        }

        private void ValidateColumnCommentVmlAnchorCapacity(
            int firstColumn,
            int count,
            MutationPlanScanBudget? budget = null) {
            XNamespace x = "urn:schemas-microsoft-com:office:excel";
            foreach (VmlDrawingPart vmlPart in InspectMutationPlanElements(_worksheetPart.VmlDrawingParts, budget)) {
                XDocument document = LoadOrCreateVmlDocument(vmlPart);
                foreach (XElement clientData in InspectMutationPlanElements(document.Descendants(), budget)
                    .Where(element => element.Name == x + "ClientData"
                        && string.Equals(
                            element.Attribute("ObjectType")?.Value,
                            "Note",
                            StringComparison.OrdinalIgnoreCase))) {
                    VmlAnchorPlacement placement = GetVmlAnchorPlacement(clientData, x);
                    if (placement == VmlAnchorPlacement.Absolute
                        || !TryParseVmlAnchor(clientData.Element(x + "Anchor"), out int[] values)) continue;

                    if (placement == VmlAnchorPlacement.OneCell) {
                        int oneBasedFromColumn = values[0] + 1;
                        if (oneBasedFromColumn >= firstColumn
                            && (long)values[4] + count >= ExcelA1.MaxColumns) {
                            throw new InvalidOperationException(
                                "Column insertion would move a comment note anchor beyond Excel's column limit.");
                        }
                        continue;
                    }

                    int firstSpannedColumn = values[0] + 1;
                    int lastSpannedColumn = values[4];
                    if (lastSpannedColumn < firstSpannedColumn) continue;
                    try {
                        ExcelReference? mapped = ExcelDocument.TransformColumnReference(
                            ExcelReference.Parse(
                                ExcelA1.CellReference(1, firstSpannedColumn) + ":" +
                                ExcelA1.CellReference(1, lastSpannedColumn)),
                            firstColumn,
                            lastDeletedColumn: 0,
                            count,
                            deleting: false);
                        if (mapped?.End.Column >= ExcelA1.MaxColumns) {
                            throw new ArgumentOutOfRangeException(nameof(count));
                        }
                    } catch (ArgumentOutOfRangeException) {
                        throw new InvalidOperationException(
                            "Column insertion would move a comment note anchor beyond Excel's column limit.");
                    }
                }
            }
        }

        private void ValidateColumnConnectionParameters(
            int firstColumn,
            int count,
            bool deleting,
            MutationPlanScanBudget? budget = null) {
            HashSet<uint> connectionIds = GetWorksheetQueryConnectionIds(_worksheetPart, budget);
            foreach (WorkbookConnectionRoot root in LoadWorkbookConnectionRoots(budget)) {
                foreach (OfficeXmlNode connection in InspectMutationPlanElements(root.Connections, budget)) {
                    foreach (OfficeXmlNode parameter in InspectMutationPlanElements(EnumerateConnectionParameters(connection), budget)) {
                        if (parameter.Attribute("cell") is not string reference
                            || !ExcelReference.TryParse(reference, out ExcelReference? parsed)
                            || !ConnectionParameterTargetsCurrentSheet(connection, parsed!, connectionIds)) continue;
                        ExcelReference? mapped;
                        try {
                            mapped = ExcelDocument.TransformColumnReference(
                                parsed!,
                                firstColumn,
                                firstColumn + count - 1,
                                count,
                                deleting);
                        } catch (ArgumentOutOfRangeException) {
                            throw new InvalidOperationException(
                                $"Column insertion would move cell-backed connection parameter '{reference}' beyond the Excel column limit.");
                        }
                        if (deleting && mapped == null) {
                            throw new InvalidOperationException(
                                $"Cannot delete cell-backed connection parameter reference '{reference}'. Update or remove the parameter first.");
                        }
                    }
                }
            }
        }

        private void RemapColumnConnectionParameters(
            int firstColumn,
            int count,
            bool deleting,
            CancellationToken cancellationToken) {
            HashSet<uint> connectionIds = GetWorksheetQueryConnectionIds(_worksheetPart);
            foreach (WorkbookConnectionRoot root in LoadWorkbookConnectionRoots()) {
                bool changed = false;
                foreach (OfficeXmlNode connection in root.Connections) {
                    foreach (OfficeXmlNode parameter in EnumerateConnectionParameters(connection)) {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (parameter.Attribute("cell") is not string reference
                            || !ExcelReference.TryParse(reference, out ExcelReference? parsed)
                            || !ConnectionParameterTargetsCurrentSheet(connection, parsed!, connectionIds)) continue;
                        ExcelReference? mapped = ExcelDocument.TransformColumnReference(
                            parsed!,
                            firstColumn,
                            firstColumn + count - 1,
                            count,
                            deleting);
                        if (mapped == null) parameter.Remove();
                        else parameter.SetAttribute("cell", mapped.ToString());
                        changed = true;
                    }
                    foreach (OfficeXmlNode parameters in connection.Children(ConnectionMarkup, "parameters").ToList()) {
                        uint parameterCount = (uint)parameters.Children(ConnectionMarkup, "parameter").Count;
                        if (parameterCount == 0U) parameters.Remove();
                        else parameters.SetUInt32Attribute("count", parameterCount);
                    }
                }
                if (changed) root.Save();
            }
        }

        private void RemapColumnCommentVml(
            int firstColumn,
            int count,
            bool deleting) {
            VmlDrawingPart? vmlPart = TryGetCommentVmlPart();
            if (vmlPart == null) {
                CleanupCommentArtifacts();
                return;
            }

            XDocument document = LoadOrCreateVmlDocument(vmlPart);
            XElement? root = document.Root;
            if (root == null) return;
            XNamespace v = "urn:schemas-microsoft-com:vml";
            XNamespace x = "urn:schemas-microsoft-com:office:excel";
            bool changed = false;
            foreach (XElement shape in root.Elements(v + "shape").ToList()) {
                XElement? clientData = shape.Element(x + "ClientData");
                if (clientData == null
                    || !string.Equals(clientData.Attribute("ObjectType")?.Value, "Note", StringComparison.OrdinalIgnoreCase)
                    || !TryParseVmlCoordinate(clientData.Element(x + "Row")?.Value, out int zeroBasedRow)
                    || !TryParseVmlCoordinate(clientData.Element(x + "Column")?.Value, out int zeroBasedColumn)) continue;

                ExcelReference point = ExcelReference.Parse(ExcelA1.CellReference(zeroBasedRow + 1, zeroBasedColumn + 1));
                ExcelReference? mapped = ExcelDocument.TransformColumnReference(
                    point,
                    firstColumn,
                    firstColumn + count - 1,
                    count,
                    deleting);
                if (mapped == null) {
                    shape.Remove();
                    changed = true;
                    continue;
                }

                int mappedColumn = mapped.Start.Column;
                if (mappedColumn != zeroBasedColumn + 1) {
                    clientData.SetElementValue(
                        x + "Column",
                        (mappedColumn - 1).ToString(CultureInfo.InvariantCulture));
                    changed = true;
                }
                changed |= RemapVmlAnchorColumns(
                    clientData.Element(x + "Anchor"),
                    firstColumn,
                    count,
                    deleting,
                    GetVmlAnchorPlacement(clientData, x));
            }
            if (changed) SaveVmlDocument(vmlPart, document);
            CleanupCommentArtifacts();
        }
    }
}
