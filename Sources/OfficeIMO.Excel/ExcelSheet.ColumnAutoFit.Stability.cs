using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private bool CanSkipStableAutoFitColumns(IReadOnlyList<int>? requestedColumns, CancellationToken cancellationToken) {
            if (_hasWorksheetMutations || _excelDocument.IsPackageDirty) return false;

            try {
                return _excelDocument.ReadWorksheetGridStream(this,
                    stream => HasStableAutoFitWidths(stream, requestedColumns, cancellationToken));
            } catch (Exception error) when (error is IOException or XmlException or InvalidOperationException) {
                // The ordinary measurement will read the worksheet in full if the prefix did not establish stability.
                return false;
            }
        }

        private static bool HasStableAutoFitWidths(Stream stream, IReadOnlyList<int>? requestedColumns, CancellationToken cancellationToken) {
            using var reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, IgnoreComments = true,
                IgnoreProcessingInstructions = true, IgnoreWhitespace = true
            });
            if (reader.MoveToContent() != XmlNodeType.Element || !HasWorksheetName(reader, "worksheet")) return false;

            int firstColumn = 0;
            int lastColumn = 0;
            bool sawColumns = false;
            var stableSpans = new List<(int Start, int End)>();
            while (reader.Read()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (reader.NodeType != XmlNodeType.Element || reader.Depth != 1) continue;

                if (HasWorksheetName(reader, "dimension")) {
                    TryParseDimensionColumnBounds(reader.GetAttribute("ref"), out firstColumn, out lastColumn);
                } else if (!sawColumns && HasWorksheetName(reader, "cols")) {
                    sawColumns = true;
                    ReadStableColumnSpans(reader, stableSpans, cancellationToken);
                } else if (HasWorksheetName(reader, "sheetData")) {
                    if (sawColumns && requestedColumns == null && firstColumn == 0) {
                        ReadSheetDataColumnBounds(reader, cancellationToken, out firstColumn, out lastColumn);
                    }
                    break;
                }
            }

            if (!sawColumns) return false;
            return requestedColumns != null
                ? AreRequestedColumnsCovered(requestedColumns, stableSpans)
                : AreColumnRangeCovered(firstColumn, lastColumn, stableSpans);
        }

        private static void ReadStableColumnSpans(XmlReader reader, List<(int Start, int End)> spans, CancellationToken cancellationToken) {
            using XmlReader columns = reader.ReadSubtree();
            while (columns.Read()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (columns.NodeType != XmlNodeType.Element || columns.Depth != 1 || !HasWorksheetName(columns, "col")) continue;
                if (TryReadStableColumnSpan(columns, out int start, out int end)) spans.Add((start, end));
            }
        }

        private static void ReadSheetDataColumnBounds(XmlReader reader, CancellationToken cancellationToken, out int firstColumn, out int lastColumn) {
            firstColumn = 0;
            lastColumn = 0;
            bool directRow = false;
            using XmlReader data = reader.ReadSubtree();
            while (data.Read()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (data.NodeType != XmlNodeType.Element) continue;
                if (data.Depth == 1) directRow = HasWorksheetName(data, "row");
                if (data.Depth != 2 || !directRow || !HasWorksheetName(data, "c")) continue;
                if (data.GetAttribute("r") is not string reference) continue;
                int column = ExcelA1.ParseCellRef(reference).Col;
                if (column <= 0) continue;
                if (firstColumn == 0 || column < firstColumn) firstColumn = column;
                if (column > lastColumn) lastColumn = column;
            }
        }

        private static bool HasWorksheetName(XmlReader reader, string localName) =>
            string.Equals(reader.LocalName, localName, StringComparison.Ordinal)
            && OfficeXmlNamespaces.TryGetKnownId(reader.NamespaceURI, out int namespaceId)
            && namespaceId == OfficeXmlNamespaces.SpreadsheetML;

        private static bool TryParseDimensionColumnBounds(string? reference, out int firstColumn, out int lastColumn) {
            firstColumn = 0;
            lastColumn = 0;
            if (string.IsNullOrWhiteSpace(reference)) return false;
            if (reference!.IndexOf(':') >= 0) {
                if (ExcelA1.TryParseRange(reference, out _, out firstColumn, out _, out lastColumn) && firstColumn > 0 && lastColumn >= firstColumn) {
                    return true;
                }
                firstColumn = 0;
                lastColumn = 0;
                return false;
            }
            firstColumn = lastColumn = ExcelA1.ParseCellRef(reference).Col;
            return firstColumn > 0;
        }

        private static bool TryReadStableColumnSpan(XmlReader reader, out int start, out int end) {
            start = 0;
            end = 0;
            if (!uint.TryParse(reader.GetAttribute("min"), NumberStyles.None, CultureInfo.InvariantCulture, out uint min)
                || !uint.TryParse(reader.GetAttribute("max"), NumberStyles.None, CultureInfo.InvariantCulture, out uint max)
                || min == 0 || max < min || min > ExcelA1.MaxColumns
                || reader.GetAttribute("width") == null
                || !IsTrue(reader.GetAttribute("customWidth")) || !IsTrue(reader.GetAttribute("bestFit"))) {
                return false;
            }
            start = (int)min;
            end = (int)Math.Min((uint)ExcelA1.MaxColumns, max);
            return true;
        }

        private static bool IsTrue(string? text) => text == "1" || string.Equals(text, "true", StringComparison.OrdinalIgnoreCase);

        private static bool AreRequestedColumnsCovered(IReadOnlyList<int> columns, List<(int Start, int End)> spans) {
            foreach (int column in columns) {
                if (!IsColumnCovered(column, spans)) return false;
            }
            return true;
        }

        private static bool AreColumnRangeCovered(int firstColumn, int lastColumn, List<(int Start, int End)> spans) {
            if (firstColumn <= 0 || lastColumn < firstColumn || lastColumn > ExcelA1.MaxColumns) return false;
            for (int column = firstColumn; column <= lastColumn; column++) {
                if (!IsColumnCovered(column, spans)) return false;
            }
            return true;
        }

        private static bool IsColumnCovered(int column, List<(int Start, int End)> spans) {
            foreach ((int start, int end) in spans) {
                if (column >= start && column <= end) return true;
            }
            return false;
        }
    }
}
