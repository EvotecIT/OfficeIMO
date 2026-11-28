using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Gets explicit worksheet column definitions such as custom widths and hidden ranges.
        /// </summary>
        public IReadOnlyList<ExcelColumnInfo> GetColumnDefinitions() =>
            GetColumnDefinitions(CancellationToken.None);

        /// <summary>
        /// Gets explicit worksheet column definitions, observing cancellation while deferred data is materialized.
        /// </summary>
        /// <param name="cancellationToken">Cancels deferred materialization and column inspection.</param>
        /// <exception cref="OperationCanceledException">The operation was canceled.</exception>
        public IReadOnlyList<ExcelColumnInfo> GetColumnDefinitions(CancellationToken cancellationToken) =>
            _excelDocument.ExecuteReadAfterMaterializing(() => GetColumnDefinitionsCore(cancellationToken), cancellationToken);

        private IReadOnlyList<ExcelColumnInfo> GetColumnDefinitionsCore(CancellationToken cancellationToken) {
            return _excelDocument.ReadWorksheetGridMarkup(this, worksheet => ReadColumnDefinitions(worksheet, cancellationToken));
        }

        private IReadOnlyList<ExcelColumnInfo> ReadColumnDefinitions(OfficeXmlNode worksheet, CancellationToken cancellationToken) {
            OfficeXmlNode columns = worksheet.Child(OfficeXmlNamespaces.SpreadsheetML, "cols");
            IReadOnlyList<double>? pendingWidths = _excelDocument.GetDirectColumnWidthsForSnapshot(this, cancellationToken);
            if (pendingWidths != null) {
                // A nondeferred direct-save candidate can hold newer auto-fit widths
                // than the worksheet XML. Project them without changing either state.
                columns = CloneSnapshotColumns(worksheet, columns);
                var indexes = new List<int>();
                var widths = new List<double>();
                for (int i = 0; i < pendingWidths.Count; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    double width = NormalizeColumnWidth(pendingWidths[i]);
                    if (width <= 0D) continue;
                    indexes.Add(i + 1);
                    widths.Add(width);
                }
                if (indexes.Count > 0) SetColumnWidthsCore(columns, indexes, widths.ToArray());
            }
            if (columns.IsNone) {
                return Array.Empty<ExcelColumnInfo>();
            }

            var result = new List<ExcelColumnInfo>();
            foreach (OfficeXmlNode column in columns.Children(OfficeXmlNamespaces.SpreadsheetML, "col")) {
                cancellationToken.ThrowIfCancellationRequested();
                int start = checked((int)(ReadLayoutUInt32(column, "min") ?? 0U));
                int end = checked((int)(ReadLayoutUInt32(column, "max") ?? 0U));
                if (start <= 0 || end <= 0 || end < start) {
                    continue;
                }

                result.Add(new ExcelColumnInfo {
                    StartIndex = start,
                    EndIndex = end,
                    StoredWidth = ReadLayoutDouble(column, "width"),
                    Hidden = ReadLayoutBoolean(column, "hidden"),
                    CustomWidth = ReadLayoutBoolean(column, "customWidth"),
                    StyleIndex = ReadLayoutUInt32(column, "style"),
                    OutlineLevel = ReadLayoutByte(column, "outlineLevel"),
                    Collapsed = ReadLayoutBoolean(column, "collapsed")
                });
            }

            cancellationToken.ThrowIfCancellationRequested();
            return result.AsReadOnly();
        }

        private static OfficeXmlNode CloneSnapshotColumns(OfficeXmlNode worksheet, OfficeXmlNode columns) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            if (worksheet.Tree == null) return columns.Exists ? columns.Clone() : worksheet.CreateElement(spreadsheet, "cols");

            // The parsed worksheet is shared by metadata reads. Width projection owns a detached tree.
            var namespaces = new OfficeXmlNamespaces.Table();
            if (columns.IsNone) {
                var empty = OfficeXmlTree.Create(namespaces, spreadsheet, "cols");
                return new OfficeXmlNode(empty, empty.Root);
            }
            byte[] markup = columns.OuterXml();
            var tree = OfficeXmlTree.Parse(markup, markup.Length, namespaces);
            return new OfficeXmlNode(tree, tree.Root);
        }
    }
}
