using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Read {
    /// <summary>
    /// Decodes Table parts (MS-XLSB 2.1.7.51) into canonical SpreadsheetML table definitions. Records outside the projected
    /// subset (XML maps, future records) are kept in the native part and
    /// mark the table as partially projected.
    /// </summary>
    internal static class XlsbTablePartReader {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int BrtFRTBegin = 35;
        private const int BrtFRTEnd = 36;
        private const int BrtACBegin = 37;
        private const int BrtACEnd = 38;
        private const int BrtBeginAFilter = 161;
        private const int BrtEndAFilter = 162;
        private const int BrtBeginFilterColumn = 163;
        private const int BrtEndFilterColumn = 164;
        private const int BrtBeginFilters = 165;
        private const int BrtEndFilters = 166;
        private const int BrtFilter = 167;
        private const string TableRelationshipSuffix = "/relationships/table";
        private const string SingleCellsRelationshipSuffix = "/relationships/tableSingleCells";

        /// <summary>A table formula whose text is decoded once every table of the workbook is known.</summary>
        internal sealed class PendingFormula {
            internal PendingFormula(XlsbTable table, OfficeXmlNode column, bool totals, bool array, byte[] tokens, byte[] extra, int sheetIndex) {
                Table = table; Column = column; Totals = totals; Array = array; Tokens = tokens; Extra = extra; SheetIndex = sheetIndex;
            }
            internal XlsbTable Table { get; }
            internal OfficeXmlNode Column { get; }
            internal bool Totals { get; }
            internal bool Array { get; }
            internal byte[] Tokens { get; }
            /// <summary>The formula's rgcb, which holds PtgArray values.</summary>
            internal byte[] Extra { get; }
            internal int SheetIndex { get; }
        }

        /// <summary>True when <paramref name="relationship"/> targets a Table part.</summary>
        internal static bool IsTableRelationship(XlsbPackageRelationship relationship) =>
            !relationship.IsExternal
            && relationship.Type.StartsWith("http://schemas.openxmlformats.org/officeDocument/2006", StringComparison.Ordinal)
            && (relationship.Type.EndsWith(TableRelationshipSuffix, StringComparison.Ordinal)
                || relationship.Type.EndsWith(SingleCellsRelationshipSuffix, StringComparison.Ordinal));

        internal static XlsbTable Read(byte[] bytes, string relationshipId, string partName, int sheetIndex, XlsbImportOptions options,
            XlsbRecordReadBudget budget, List<PendingFormula> pending) {
            IReadOnlyList<XlsbRecord> records;
            using (var stream = new MemoryStream(bytes, writable: false)) {
                records = XlsbRecordReader.ReadAll(stream, options.MaxRecordBytes, budget, options.CancellationToken);
            }
            InvalidDataException Invalid(string detail) => new InvalidDataException($"The XLSB table part '{partName}' {detail}.");

            OfficeXmlNode table = default;
            XlsbCellRange? range = null;
            uint id = 0, headerRows = 0, totalsRows = 0;
            string? displayName = null;
            bool partial = false, sawColumns = false, sawStyle = false, sawAltText = false, ended = false;
            int depthAc = 0, depthFrt = 0;
            List<XlsbRecord>? pendingRevision = null;
            IReadOnlyList<XlsbRecord>? tableRevision = null;
            IReadOnlyList<XlsbRecord>? autoFilterRevision = null;
            Dictionary<uint, IReadOnlyList<XlsbRecord>>? columnRevisions = null;
            OfficeXmlNode columns = default;
            OfficeXmlNode column = default;
            var captions = new List<string>();
            var columnFormulas = new List<(OfficeXmlNode Column, bool Totals, bool Array, byte[] Tokens, byte[] Extra)>();
            XlsbAutoFilter? autoFilter = null;
            XlsbAutoFilterColumn? filterColumn = null;
            bool inFilters = false;
            OfficeXmlNode sortState = default;
            foreach (XlsbRecord record in records) {
                options.CancellationToken.ThrowIfCancellationRequested();
                if (ended) throw Invalid("contains records after BrtEndList");
                // ACUID is attached to the immediately following table, filter or column record.
                if (record.Type == BrtACBegin) {
                    if (depthAc++ == 0) {
                        if (pendingRevision != null) partial = true;
                        pendingRevision = new List<XlsbRecord>();
                    }
                    pendingRevision!.Add(record);
                    continue;
                }
                if (record.Type == BrtACEnd) {
                    if (--depthAc < 0) throw Invalid("contains an unmatched BrtACEnd");
                    pendingRevision!.Add(record);
                    continue;
                }
                if (depthAc > 0) {
                    pendingRevision!.Add(record);
                    continue;
                }
                if (pendingRevision != null
                    && record.Type is not (XlsbWorksheetTableWriter.BrtBeginList or BrtBeginAFilter or XlsbWorksheetTableWriter.BrtBeginListCol)) {
                    partial = true;
                    pendingRevision = null;
                }
                if (record.Type == BrtFRTBegin) { depthFrt++; continue; }
                if (record.Type == BrtFRTEnd) { if (--depthFrt < 0) throw Invalid("contains an unmatched BrtFRTEnd"); continue; }
                if (depthFrt > 0) {
                    // The alternative text; any other later record stays in the native part.
                    if (record.Type == XlsbTableAltTextCodec.BrtList14 && depthFrt == 1 && sawStyle && !sawAltText) {
                        sawAltText = true;
                        var cursor = new XlsbBinaryCursor(record.Data);
                        cursor.Skip(4);
                        string? altText = ReadNullable(cursor, options, XlsbTableAltTextCodec.MaximumSummaryLength);
                        XlsbTableAltTextCodec.Append(table, altText, ReadNullable(cursor, options, XlsbTableAltTextCodec.MaximumSummaryLength));
                    } else partial = true;
                    continue;
                }

                if (autoFilter != null && record.Type != BrtEndAFilter) {
                    switch (record.Type) {
                        case BrtBeginFilterColumn when filterColumn == null:
                            filterColumn = XlsbWorksheetAutoFilterReader.ReadColumn(record, autoFilter);
                            autoFilter.AddColumn(filterColumn);
                            break;
                        case BrtBeginFilters when filterColumn != null && !inFilters:
                            XlsbWorksheetAutoFilterReader.ReadBeginFilters(record, filterColumn);
                            inFilters = true;
                            break;
                        case BrtFilter when inFilters:
                            filterColumn!.AddValue(XlsbWorksheetAutoFilterReader.ReadValue(record));
                            break;
                        case XlsbAutoFilterCriteria.BrtAFilterDateGroupItem when inFilters:
                            XlsbWorksheetAutoFilterReader.ReadDateGroup(record, filterColumn!);
                            break;
                        case BrtEndFilters when inFilters:
                            inFilters = false;
                            break;
                        case BrtEndFilterColumn when filterColumn != null && !inFilters && !filterColumn.InCustomFilters:
                            // A column the projection leaves out keeps the table partial, so an edit cannot drop it.
                            if (filterColumn.HasUnsupportedContent) {
                                autoFilter.HasUnsupportedContent = true;
                                partial = true;
                            }
                            filterColumn = null;
                            break;
                        case XlsbAutoFilterCriteria.BrtColorFilter when filterColumn != null && !inFilters:
                        case XlsbAutoFilterCriteria.BrtIconFilter when filterColumn != null && !inFilters:
                        case XlsbAutoFilterCriteria.BrtTop10Filter when filterColumn != null && !inFilters:
                        case XlsbAutoFilterCriteria.BrtDynamicFilter when filterColumn != null && !inFilters:
                        case XlsbAutoFilterCriteria.BrtBeginCustomFilters when filterColumn != null && !inFilters:
                        case XlsbAutoFilterCriteria.BrtEndCustomFilters when filterColumn != null && !inFilters:
                        case XlsbAutoFilterCriteria.BrtCustomFilter when filterColumn != null && !inFilters:
                            XlsbWorksheetAutoFilterReader.ReadCriterion(record, filterColumn);
                            break;
                        default:
                            // Unknown records are kept natively.
                            if (filterColumn != null) filterColumn.HasUnsupportedContent = true;
                            autoFilter.HasUnsupportedContent = true;
                            partial = true;
                            break;
                    }
                    continue;
                }

                switch (record.Type) {
                    case XlsbWorksheetTableWriter.BrtBeginList: {
                        if (table.Exists) throw Invalid("contains more than one BrtBeginList");
                        var cursor = new XlsbBinaryCursor(record.Data);
                        int rfxOffset = 0;
                        range = XlsbWorksheetFeatureReader.ReadRfX(record.Data, ref rfxOffset, partName);
                        cursor.Skip(16);
                        uint listType = cursor.ReadUInt32();
                        id = cursor.ReadUInt32();
                        headerRows = cursor.ReadUInt32();
                        totalsRows = cursor.ReadUInt32();
                        uint flags = cursor.ReadUInt32();
                        uint[] formats = ReadFormats(cursor, 6);
                        uint connection = cursor.ReadUInt32();
                        string? name = ReadNullable(cursor, options);
                        displayName = ReadNullable(cursor, options);
                        string? comment = ReadNullable(cursor, options);
                        string?[] cellStyles = { ReadNullable(cursor, options), ReadNullable(cursor, options), ReadNullable(cursor, options) };
                        if (id < 1U || id > 0xFFFFFFFEU || headerRows > 1U || totalsRows > 1U || string.IsNullOrEmpty(displayName)
                            || range.LastRow - range.FirstRow + 1 <= headerRows + totalsRows) {
                            throw Invalid("declares an invalid table id, name, range or row counts");
                        }
                        partial |= listType != 0U || (flags & 0x02U) != 0 || connection != 0U;
                        var tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, "table");
                        table = new OfficeXmlNode(tree, tree.Root);
                        tableRevision = pendingRevision;
                        pendingRevision = null;
                        table.SetUInt32Attribute("id", id);
                        if (name != null) table.SetAttribute("name", name);
                        table.SetAttribute("displayName", displayName);
                        table.SetAttribute("ref", range.ToA1Reference());
                        table.SetUInt32Attribute("headerRowCount", headerRows);
                        if (totalsRows != 0U) table.SetUInt32Attribute("totalsRowCount", totalsRows);
                        table.SetBooleanAttribute("totalsRowShown", (flags & 0x01U) != 0);
                        if ((flags & 0x04U) != 0) table.SetBooleanAttribute("insertRow", true);
                        if ((flags & 0x08U) != 0) table.SetBooleanAttribute("insertRowShift", true);
                        if ((flags & 0x10U) != 0) table.SetBooleanAttribute("published", true);
                        if (comment != null) table.SetAttribute("comment", comment);
                        WriteFormats(table, XlsbWorksheetTableWriter.TableFormats, formats, cellStyles);
                        break;
                    }
                    case BrtBeginAFilter when table.Exists && columns.IsNone && autoFilter == null:
                        if (record.Data.Length != 16) throw Invalid("contains an invalid BrtBeginAFilter");
                        autoFilterRevision = pendingRevision;
                        pendingRevision = null;
                        int filterOffset = 0;
                        autoFilter = new XlsbAutoFilter(XlsbWorksheetFeatureReader.ReadRfX(record.Data, ref filterOffset, partName));
                        break;
                    case BrtEndAFilter:
                        if (autoFilter == null || filterColumn != null || inFilters || table.Child(Spreadsheet, "autoFilter").Exists) {
                            throw Invalid("contains an unmatched AutoFilter end record");
                        }
                        XlsbWorksheetAutoFilterProjector.Append(table, autoFilter);
                        autoFilter = null;
                        break;
                    case >= XlsbSortStateCodec.BrtBeginSortState and <= XlsbSortStateCodec.BrtEndSortCond when table.Exists && !sawColumns:
                        if (!XlsbSortStateCodec.TryRead(record, ref sortState, partName, options)) partial = true;
                        if (record.Type == XlsbSortStateCodec.BrtEndSortState) table.Append(sortState);
                        break;
                    case XlsbWorksheetTableWriter.BrtBeginListCols when table.Exists && !sawColumns:
                        sawColumns = true;
                        columns = table.CreateElement(Spreadsheet, "tableColumns");
                        break;
                    case XlsbWorksheetTableWriter.BrtBeginListCol when columns.Exists && column.IsNone: {
                        var cursor = new XlsbBinaryCursor(record.Data);
                        uint columnId = cursor.ReadUInt32();
                        uint ilta = cursor.ReadUInt32();
                        uint[] formats = ReadFormats(cursor, 3);
                        uint queryField = cursor.ReadUInt32();
                        string? uniqueName = ReadNullable(cursor, options);
                        string? caption = ReadNullable(cursor, options);
                        string? total = ReadNullable(cursor, options);
                        string?[] cellStyles = { ReadNullable(cursor, options), ReadNullable(cursor, options), ReadNullable(cursor, options) };
                        if (columnId < 1U || string.IsNullOrEmpty(caption) || ilta > 9U) throw Invalid("declares an invalid table column");
                        partial |= queryField != 0U || uniqueName != null;
                        column = columns.CreateElement(Spreadsheet, "tableColumn");
                        if (pendingRevision != null) {
                            columnRevisions ??= new Dictionary<uint, IReadOnlyList<XlsbRecord>>();
                            if (columnRevisions.ContainsKey(columnId)) partial = true;
                            else columnRevisions.Add(columnId, pendingRevision);
                            pendingRevision = null;
                        }
                        column.SetUInt32Attribute("id", columnId);
                        column.SetAttribute("name", Utilities.ExcelSanitizer.EncodeTableColumnName(caption!));
                        if (ilta != 0U) column.SetAttribute("totalsRowFunction", XlsbWorksheetTableWriter.TotalsFunctionTokens[(int)ilta]);
                        if (total != null) column.SetAttribute("totalsRowLabel", total);
                        WriteFormats(column, XlsbWorksheetTableWriter.ColumnFormats, formats, cellStyles);
                        captions.Add(caption!);
                        break;
                    }
                    case XlsbWorksheetTableWriter.BrtListCCFmla when column.Exists:
                    case XlsbWorksheetTableWriter.BrtListTrFmla when column.Exists: {
                        if (record.Data.Length < 9) throw Invalid("contains a truncated table formula");
                        bool array = (record.Data[0] & 0x02) != 0;
                        int cce = checked((int)BitConverter.ToUInt32(record.Data, 1));
                        if (cce < 0 || cce > record.Data.Length - 9) throw Invalid("contains a truncated table formula");
                        byte[] tokens = new byte[cce];
                        Buffer.BlockCopy(record.Data, 5, tokens, 0, cce);
                        int cb = checked((int)BitConverter.ToUInt32(record.Data, 5 + cce));
                        if (cb < 0 || cb > record.Data.Length - 9 - cce) throw Invalid("contains a truncated table formula");
                        byte[] extra = new byte[cb];
                        Buffer.BlockCopy(record.Data, 9 + cce, extra, 0, cb);
                        columnFormulas.Add((column, record.Type == XlsbWorksheetTableWriter.BrtListTrFmla, array, tokens, extra));
                        break;
                    }
                    case XlsbWorksheetTableWriter.BrtEndListCol when column.Exists:
                        columns.Append(column);
                        column = default;
                        break;
                    case XlsbWorksheetTableWriter.BrtEndListCols when columns.Exists && column.IsNone:
                        columns.SetUInt32Attribute("count", (uint)columns.Children().Count);
                        table.Append(columns);
                        columns = default;
                        break;
                    case XlsbWorksheetTableWriter.BrtTableStyleClient when sawColumns && columns.IsNone && !sawStyle: {
                        sawStyle = true;
                        var cursor = new XlsbBinaryCursor(record.Data);
                        ushort flags = cursor.ReadUInt16();
                        string? style = ReadNullable(cursor, options);
                        OfficeXmlNode info = XlsbWorksheetMarkup.Append(table, "tableStyleInfo");
                        if (style != null) info.SetAttribute("name", style);
                        info.SetBooleanAttribute("showFirstColumn", (flags & 0x01) != 0);
                        info.SetBooleanAttribute("showLastColumn", (flags & 0x02) != 0);
                        info.SetBooleanAttribute("showRowStripes", (flags & 0x04) != 0);
                        info.SetBooleanAttribute("showColumnStripes", (flags & 0x08) != 0);
                        break;
                    }
                    case XlsbWorksheetTableWriter.BrtEndList when table.Exists && sawStyle:
                        ended = true;
                        break;
                    default:
                        // XML column properties and other optional records stay in the native part.
                        if (table.IsNone) throw Invalid("does not start with BrtBeginList");
                        partial = true;
                        break;
                }
            }
            if (!ended || depthAc != 0 || depthFrt != 0 || table.IsNone || columns.Exists || column.Exists || autoFilter != null) {
                throw Invalid("is incomplete");
            }
            if (captions.Count != range!.LastColumn - range.FirstColumn + 1) throw Invalid("does not define one column per range column");

            var result = new XlsbTable(relationshipId, partName, table, id, displayName!, range, headerRows, totalsRows,
                captions, partial, tableRevision, autoFilterRevision, columnRevisions);
            foreach (var formula in columnFormulas) {
                pending.Add(new PendingFormula(result, formula.Column, formula.Totals, formula.Array, formula.Tokens, formula.Extra, sheetIndex));
            }
            return result;
        }

        /// <summary>Adds decodable calculated-column and totals formulas; an undecodable one leaves the table partial.</summary>
        internal static void ResolveFormulas(IEnumerable<PendingFormula> pending, XlsbWorkbook workbook) {
            foreach (PendingFormula formula in pending) {
                string? text;
                bool decoded;
                try {
                    decoded = XlsbFormulaTextReader.TryRead(formula.Tokens, out text, workbook, formula.SheetIndex, formula.Extra);
                } catch (NotSupportedException) {
                    decoded = false;
                    text = null;
                }
                if (!decoded || string.IsNullOrEmpty(text)) {
                    // The native part keeps the formula; the projection omits it and the table counts as partial.
                    formula.Table.HasUnsupportedContent = formula.Table.HasUnreadFormula = true;
                    continue;
                }
                OfficeXmlNode element = formula.Column.CreateElement(Spreadsheet,
                    formula.Totals ? "totalsRowFormula" : "calculatedColumnFormula");
                element.SetInnerText(text!);
                if (formula.Array) element.SetBooleanAttribute("array", true);
                if (formula.Totals) formula.Column.Append(element);
                else formula.Column.InsertBefore(element, formula.Column.FirstChild);
            }
        }

        private static uint[] ReadFormats(XlsbBinaryCursor cursor, int count) {
            var formats = new uint[count];
            for (int index = 0; index < count; index++) formats[index] = cursor.ReadUInt32();
            return formats;
        }

        private static void WriteFormats(OfficeXmlNode element, string[] names, uint[] formats, string?[] cellStyles) {
            for (int index = 0; index < formats.Length; index++) {
                if (formats[index] != 0xFFFFFFFFU) element.SetUInt32Attribute(names[index], formats[index]);
            }
            for (int index = 0; index < cellStyles.Length; index++) {
                if (cellStyles[index] != null) element.SetAttribute(XlsbWorksheetTableWriter.CellStyles[index], cellStyles[index]);
            }
        }

        private static string? ReadNullable(XlsbBinaryCursor cursor, XlsbImportOptions options, uint maximum = 32_767) {
            uint count = cursor.ReadUInt32();
            if (count == 0xFFFFFFFFU) return null;
            if (count <= maximum && count > (uint)options.MaxStringCharacters) throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(options.MaxStringCharacters), options.MaxStringCharacters, message: "A table string is too long.");
            if (count > maximum) throw new InvalidDataException("A table string is too long.");
            return Encoding.Unicode.GetString(cursor.ReadBytes(checked((int)count * 2)));
        }
    }
}
