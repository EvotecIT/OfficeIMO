using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Encodes worksheet tables as Table parts (MS-XLSB 2.1.7.51) and the worksheet's LISTPARTS collection
    /// (2.4.103, 2.4.707, 2.4.457).
    /// </summary>
    internal static class XlsbWorksheetTableWriter {
        internal const string ContentType = "application/vnd.ms-excel.table";
        internal const string RelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
        internal const int BrtBeginList = 343;
        internal const int BrtEndList = 344;
        internal const int BrtBeginListCols = 345;
        internal const int BrtEndListCols = 346;
        internal const int BrtBeginListCol = 347;
        internal const int BrtEndListCol = 348;
        internal const int BrtListCCFmla = 351;
        internal const int BrtListTrFmla = 352;
        internal const int BrtTableStyleClient = 513;
        internal const int BrtBeginListParts = 660;
        internal const int BrtListPart = 661;
        internal const int BrtEndListParts = 662;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const uint NoDxf = 0xFFFFFFFFU;
        private const int MaximumNameLength = 255;
        private const int MaximumTotalLabelLength = 8189;

        // ListTotalRowFunction (MS-XLSB 2.5.88) values for CT_TableColumn totalsRowFunction.
        internal static readonly string[] TotalsFunctionTokens = {
            "none", "average", "count", "countNums", "max", "min", "sum", "stdDev", "var", "custom"
        };

        /// <summary>Differential format attributes of CT_Table and CT_TableColumn in the order their records store them.</summary>
        internal static readonly string[] TableFormats = {
            "headerRowDxfId", "dataDxfId", "totalsRowDxfId", "tableBorderDxfId", "headerRowBorderDxfId", "totalsRowBorderDxfId"
        };

        internal static readonly string[] ColumnFormats = { "headerRowDxfId", "dataDxfId", "totalsRowDxfId" };

        internal static readonly string[] CellStyles = { "headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle" };

        private static readonly string[] TableAttributes = new[] {
            "id", "name", "displayName", "ref", "tableType", "headerRowCount", "totalsRowCount", "totalsRowShown",
            "insertRow", "insertRowShift", "published", "comment",
        }.Concat(TableFormats).Concat(CellStyles).ToArray();

        private static readonly string[] ColumnAttributes = new[] { "id", "name", "totalsRowFunction", "totalsRowLabel" }
            .Concat(ColumnFormats).Concat(CellStyles).ToArray();

        private static readonly string[] StyleAttributes = { "name", "showFirstColumn", "showLastColumn", "showRowStripes", "showColumnStripes" };

        internal static void Append(XlsbWorksheetFeatureRecords records, XlsbWorksheetFeatureContext context) {
            (context.Formulas as XlsbFormulaWriteContext)?.Kept.EnsureReplaced(context.Sheet, XlsbWriteLoss.Codes.Table);
            records.TableParts.AddRange(Create(context));
        }

        /// <summary>Validates and encodes the worksheet's tables, adding one Table part per table to <see cref="XlsbWorksheetFeatureContext.Parts"/>.</summary>
        /// <param name="context">The worksheet being written.</param>
        /// <param name="keptIds">Relationship ids of tables whose source part stays, which are only listed.</param>
        internal static IReadOnlyList<XlsbGeneratedRecord> Create(XlsbWorksheetFeatureContext context, ICollection<string>? keptIds = null) {
            string sheetName = context.Sheet.Name;
            ExcelPartRef worksheetPart = ExcelPartRef.Worksheet(context.Sheet);
            OfficeXmlNode collection = context.WorksheetMarkup.Child(Spreadsheet, "tableParts");
            ExcelPartRef[] definitions = worksheetPart.PartsOfKind(ExcelPartKind.Table).ToArray();
            if (collection.IsNone && definitions.Length == 0) return Array.Empty<XlsbGeneratedRecord>();
            if (collection.IsNone || collection.NextSiblingNamed(Spreadsheet, "tableParts").Exists
                || ExcelDocument.HasMiscellaneousPartChildren(collection)
                || collection.Children().ToList().Any(child => !child.Is(Spreadsheet, "tablePart"))
                || XlsbOpenXmlAttributeValidator.FindUnsupported(collection, new[] { "count" }).HasValue) {
                throw new NotSupportedException($"Native XLSB generation requires one plain tableParts collection on worksheet '{sheetName}'.");
            }

            var listed = new HashSet<ExcelPartRef>();
            var tables = new List<(string RelationshipId, OfficeXmlNode Table)>();
            foreach (OfficeXmlNode reference in collection.Children(Spreadsheet, "tablePart")) {
                string? id = reference.Attribute(OfficeXmlNamespaces.Relationships, "id");
                ExcelPartRef definition = worksheetPart.GetPartById(id);
                if (string.IsNullOrEmpty(id) || reference.FirstChild.Exists || ExcelDocument.HasMiscellaneousPartChildren(reference)
                    || XlsbOpenXmlAttributeValidator.FindUnsupported(reference, Array.Empty<string>(), IsRelationshipId).HasValue
                    || definition.Kind != ExcelPartKind.Table || !listed.Add(definition)) {
                    throw new NotSupportedException($"Native XLSB generation found a table reference that does not name one table part on worksheet '{sheetName}'.");
                }
                if (ExcelDocument.HasPartRelationships(definition)) {
                    throw new NotSupportedException($"Native XLSB generation does not support query tables or other parts related to a table on worksheet '{sheetName}'.");
                }
                OfficeXmlNode table = definition.Root;
                if (!table.Is(Spreadsheet, "table"))
                    throw new NotSupportedException($"Native XLSB generation found an empty table part on worksheet '{sheetName}'.");
                tables.Add((id!, table));
            }
            if (definitions.Any(definition => !listed.Contains(definition))) {
                throw new NotSupportedException($"Native XLSB generation found a table part that the worksheet does not list on worksheet '{sheetName}'.");
            }
            if (tables.Count == 0) return Array.Empty<XlsbGeneratedRecord>();

            // Encode every table before adding parts so a refusal leaves the package plan unchanged.
            var encoded = tables.Select(item => keptIds?.Contains(item.RelationshipId) == true ? null : CreateTablePart(context, item.Table)).ToArray();
            XlsbWorksheetPackageParts parts = context.Parts
                ?? throw new NotSupportedException($"Native XLSB rewriting cannot add table parts to worksheet '{sheetName}'; save as .xlsx to retain the tables.");
            var result = new List<XlsbGeneratedRecord>(encoded.Length + 2) {
                new XlsbGeneratedRecord(BrtBeginListParts, UInt32Payload(checked((uint)encoded.Length)))
            };
            for (int index = 0; index < encoded.Length; index++) {
                string relationshipId = tables[index].RelationshipId;
                if (encoded[index] is { } content) {
                    string partName = parts.Names.Next("xl/tables/table", ".bin");
                    parts.AddPart(new XlsbGeneratedPart(partName, ContentType, content));
                    relationshipId = parts.AddRelationship(RelationshipType, partName, relationshipId);
                }
                using var payload = new MemoryStream(4 + relationshipId.Length * 2);
                XlsbPayloadWriter.WriteNullableWideString(payload, relationshipId);
                result.Add(new XlsbGeneratedRecord(BrtListPart, payload.ToArray()));
            }
            result.Add(new XlsbGeneratedRecord(BrtEndListParts, Array.Empty<byte>()));
            return result;
        }

        /// <summary>
        /// Re-encodes the Table parts of a loaded worksheet whose definitions changed since load, keeping their part names and
        /// relationships. Unchanged tables keep their native bytes.
        /// </summary>
        internal static void Rewrite(XlsbWorksheetFeatureContext context, IEnumerable<(ExcelPartRef Part, Model.XlsbTable Source)> kept,
            Model.XlsbWorkbook workbook, XlsbFormulaWriteContext formulas, IDictionary<string, byte[]> replacements, ISet<string> generatedParts) {
            foreach (var (part, table) in kept) {
                OfficeXmlNode current = part.Root;
                if (!current.Is(Spreadsheet, "table"))
                    throw new NotSupportedException($"Native XLSB rewriting found an empty table part on worksheet '{context.Sheet.Name}'.");
                if (formulas.SourceFormulas.Matches(current, table)) continue;
                if (table.HasUnsupportedContent) {
                    throw new NotSupportedException($"Native XLSB rewriting cannot change table '{table.DisplayName}' on worksheet '{context.Sheet.Name}' because its native part holds content outside the supported table subset; save as .xlsx to retain that change.");
                }
                if (XlsbWorkbookMarkup.ReadUInt32(current, "id") != table.Id) {
                    throw new NotSupportedException($"Native XLSB rewriting cannot change the id of table '{table.DisplayName}' on worksheet '{context.Sheet.Name}'; formulas refer to tables by id.");
                }
                EnsureColumnsRemovable(table, current, context, workbook, formulas);
                replacements[table.PartName] = CreateTablePart(context, current, table);
                generatedParts.Add(table.PartName);
            }
        }

        /// <summary>Refuses to remove columns that formulas or slicers kept by the save still use. <see cref="XlsbReferenceMap"/> moves references to the others.</summary>
        private static void EnsureColumnsRemovable(Model.XlsbTable table, OfficeXmlNode current, XlsbWorksheetFeatureContext context, Model.XlsbWorkbook workbook, XlsbFormulaWriteContext formulas) {
            uint?[] before = ReadColumnIds(table.Definition), after = ReadColumnIds(current);
            int[] removed = Enumerable.Range(0, before.Length).Where(index => !after.Contains(before[index])).ToArray();
            if (!after.Where(id => before.Contains(id)).SequenceEqual(before.Where(id => after.Contains(id)))) {
                throw new NotSupportedException($"Native XLSB rewriting cannot reorder columns of table '{table.DisplayName}' on worksheet '{context.Sheet.Name}'; formulas refer to table columns by position.");
            }
            if (removed.Length == 0) return;
            var used = formulas.ReferencedColumns ??= XlsbKeptFormulas.ReferencedColumns(context.Document, workbook, formulas.Names, formulas.Kept, formulas.SourceFormulas);
            string? user = removed.Any(index => used.Contains((table.Id, index))) ? "formulas in the source refer to it"
                : XlsbTableSlicers.Filter(workbook, table.Id, removed.Select(index => before[index]).OfType<uint>().ToArray()) ? "a slicer filters it" : null;
            if (user == null) return;
            string columns = string.Join(", ", removed.Select(index => $"'{table.Columns[index]}'"));
            throw new NotSupportedException($"Native XLSB rewriting cannot remove column {columns} from table '{table.DisplayName}' on worksheet '{context.Sheet.Name}' because {user}; save as .xlsx to retain that change.");
        }

        /// <summary>Refuses to remove a table that a formula, a pivot table or a slicer kept by the save still uses.</summary>
        internal static void EnsureRemovable(Model.XlsbTable table, ExcelDocument document, Model.XlsbWorkbook workbook, XlsbFormulaWriteContext formulas, string sheetName) {
            string? user = XlsbKeptFormulas.FindTables(document, workbook, formulas.Names, formulas.Kept, formulas.SourceFormulas).Contains(table.Id) ? "formulas in the source refer to it"
                : XlsbPivotCacheTable.IsSource(document, table.DisplayName) ? "a pivot table takes its data from it"
                : XlsbTableSlicers.Filter(workbook, table.Id) ? "a slicer filters it" : null;
            if (user != null) throw new NotSupportedException($"Native XLSB rewriting cannot remove table '{table.DisplayName}' from worksheet '{sheetName}' because {user}; save as .xlsx to retain that change.");
        }

        private static uint?[] ReadColumnIds(OfficeXmlNode table) => table.Child(Spreadsheet, "tableColumns")
            .Children(Spreadsheet, "tableColumn").ToList().Select(column => XlsbWorkbookMarkup.ReadUInt32(column, "id")).ToArray();

        /// <summary>Encodes one CT_Table as the TABLE record sequence of a Table part.</summary>
        internal static byte[] CreateTablePart(XlsbWorksheetFeatureContext context, OfficeXmlNode table, Model.XlsbTable? original = null) {
            string sheetName = context.Sheet.Name;
            string label = table.Attribute("displayName") ?? table.Attribute("name") ?? "(unnamed)";
            NotSupportedException Refuse(string detail) =>
                new NotSupportedException($"Native XLSB generation cannot encode table '{label}' on worksheet '{sheetName}': {detail}.");

            if (XlsbOpenXmlAttributeValidator.FindUnsupported(table, TableAttributes) is OfficeXmlAttribute attribute) {
                throw Refuse($"attribute '{attribute.LocalName}' (connections are not encoded)");
            }
            if (table.Attribute("tableType") is string tableType && tableType != "worksheet") {
                throw Refuse("XML-mapped and query tables are not supported");
            }
            if (ExcelDocument.HasMiscellaneousPartChildren(table)
                || table.Children().ToList().Any(child => child.NamespaceId != Spreadsheet || child.LocalName is not ("autoFilter" or "sortState" or "tableColumns" or "tableStyleInfo" or "extLst"))
                || table.Children(Spreadsheet, "autoFilter").Count > 1 || table.Children(Spreadsheet, "tableColumns").Count != 1
                || table.Children(Spreadsheet, "tableStyleInfo").Count > 1) {
                throw Refuse("only autoFilter, sortState, tableColumns, tableStyleInfo and extLst children are supported");
            }

            uint id = XlsbWorkbookMarkup.ReadUInt32(table, "id") ?? 0U;
            if (id < 1U || id > 0xFFFFFFFEU) throw Refuse("the table id must be between 1 and 4294967294");
            string? displayName = table.Attribute("displayName");
            if (string.IsNullOrEmpty(displayName) || displayName!.Length > MaximumNameLength
                || displayName.StartsWith("_xl", StringComparison.OrdinalIgnoreCase)) {
                throw Refuse("the display name must have 1 to 255 characters and not start with _xl");
            }
            string? name = table.Attribute("name");
            if (name != null && name.Length > MaximumNameLength) throw Refuse("the name exceeds 255 characters");
            string? comment = table.Attribute("comment");
            if (comment != null && comment.Length > MaximumNameLength) throw Refuse("the comment exceeds 255 characters");
            if (table.Attribute("ref") is not string reference
                || !XlsbPayloadWriter.TryParseRange(reference, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)) {
                throw Refuse($"the range '{table.Attribute("ref")}' is invalid");
            }
            uint headerRows = XlsbWorkbookMarkup.ReadUInt32(table, "headerRowCount") ?? 1U;
            uint totalsRows = XlsbWorkbookMarkup.ReadUInt32(table, "totalsRowCount") ?? 0U;
            if (headerRows > 1U || totalsRows > 1U) throw Refuse("only zero or one header and totals rows are supported");
            if (lastRow - firstRow + 1 <= headerRows + totalsRows) throw Refuse("the range must hold at least one data row");

            OfficeXmlNode columnsNode = table.Child(Spreadsheet, "tableColumns");
            List<OfficeXmlNode> columns = columnsNode.Children(Spreadsheet, "tableColumn").ToList();
            int width = lastColumn - firstColumn + 1;
            if (ExcelDocument.HasMiscellaneousPartChildren(columnsNode) || columnsNode.Children().Count != columns.Count
                || XlsbOpenXmlAttributeValidator.FindUnsupported(columnsNode, new[] { "count" }).HasValue
                || columns.Count != width) {
                throw Refuse("the table must define exactly one column per range column");
            }

            var records = new List<XlsbGeneratedRecord>();
            AppendRevision(records, original?.Revision);
            using (var payload = new MemoryStream(96 + (displayName.Length + (name?.Length ?? 0)) * 2)) {
                XlsbPayloadWriter.WriteRfX(payload, firstRow, firstColumn, lastRow, lastColumn);
                XlsbPayloadWriter.WriteUInt32(payload, 0U); // lt: LTRANGE
                XlsbPayloadWriter.WriteUInt32(payload, id);
                XlsbPayloadWriter.WriteUInt32(payload, headerRows);
                XlsbPayloadWriter.WriteUInt32(payload, totalsRows);
                uint flags = 0;
                // CT_Table totalsRowShown defaults to true.
                if (XlsbWorkbookMarkup.ReadBoolean(table, "totalsRowShown") ?? true) flags |= 0x01U;
                if (XlsbWorkbookMarkup.ReadBoolean(table, "insertRow") == true) flags |= 0x04U;
                if (XlsbWorkbookMarkup.ReadBoolean(table, "insertRowShift") == true) flags |= 0x08U;
                if (XlsbWorkbookMarkup.ReadBoolean(table, "published") == true) flags |= 0x10U;
                XlsbPayloadWriter.WriteUInt32(payload, flags);
                foreach (string format in TableFormats) XlsbPayloadWriter.WriteUInt32(payload, ReadFormat(table, format, context.Document));
                XlsbPayloadWriter.WriteUInt32(payload, 0U); // dwConnID
                XlsbPayloadWriter.WriteNullableWideString(payload, name);
                XlsbPayloadWriter.WriteNullableWideString(payload, displayName);
                XlsbPayloadWriter.WriteNullableWideString(payload, comment);
                foreach (string style in CellStyles) XlsbPayloadWriter.WriteNullableWideString(payload, ReadCellStyle(table, style, Refuse));
                records.Add(new XlsbGeneratedRecord(BrtBeginList, payload.ToArray()));
            }

            OfficeXmlNode autoFilter = table.Child(Spreadsheet, "autoFilter");
            if (autoFilter.Exists) {
                if (headerRows == 0U) throw Refuse("a table without a header row cannot carry an AutoFilter");
                AppendRevision(records, original?.AutoFilterRevision);
                records.AddRange(XlsbWorksheetAutoFilterWriter.CreateRecords(autoFilter, context.Sheet));
            }

            records.AddRange(Biff12.XlsbSortStateCodec.CreateRecords(Biff12.XlsbSortStateCodec.Find(table), context.Sheet));
            records.Add(new XlsbGeneratedRecord(BrtBeginListCols, UInt32Payload(checked((uint)columns.Count))));
            var ids = new HashSet<uint>();
            var captions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < columns.Count; index++) {
                OfficeXmlNode column = columns[index];
                if (original?.ColumnRevisions is { } revisions && XlsbWorkbookMarkup.ReadUInt32(column, "id") is uint columnId
                    && revisions.TryGetValue(columnId, out var revision)) AppendRevision(records, revision);
                records.AddRange(CreateColumn(context, displayName, column, firstColumn + index, firstRow, lastRow, headerRows, totalsRows, ids, captions, Refuse));
            }
            records.Add(new XlsbGeneratedRecord(BrtEndListCols, Array.Empty<byte>()));
            records.Add(new XlsbGeneratedRecord(BrtTableStyleClient, CreateStyle(table.Child(Spreadsheet, "tableStyleInfo"), Refuse)));
            XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Table, context.Sheet,
                () => records.AddRange(Biff12.XlsbTableAltTextCodec.CreateRecords(table, label, sheetName)), reference);
            records.Add(new XlsbGeneratedRecord(BrtEndList, Array.Empty<byte>()));

            using var output = new MemoryStream();
            foreach (XlsbGeneratedRecord record in records) Biff12.XlsbRecordWriter.Write(output, record.Type, record.Payload);
            return output.ToArray();
        }

        // A table keeps its other content when the format it names was left out with the workbook's formatting.
        private static uint ReadFormat(OfficeXmlNode element, string attribute, ExcelDocument document) =>
            XlsbWorkbookMarkup.ReadUInt32(element, attribute) is uint format && format < XlsbDifferentialFormats.Count(document) ? format : NoDxf;

        private static void AppendRevision(List<XlsbGeneratedRecord> output, IReadOnlyList<Biff12.XlsbRecord>? revision) {
            if (revision == null) return;
            foreach (Biff12.XlsbRecord record in revision) output.Add(new XlsbGeneratedRecord(record.Type, record.Data));
        }

        private static IEnumerable<XlsbGeneratedRecord> CreateColumn(XlsbWorksheetFeatureContext context, string tableName, OfficeXmlNode column, int sheetColumn,
            int firstRow, int lastRow, uint headerRows, uint totalsRows, HashSet<uint> ids, HashSet<string> captions,
            Func<string, NotSupportedException> refuse) {
            if (XlsbOpenXmlAttributeValidator.FindUnsupported(column, ColumnAttributes) is OfficeXmlAttribute attribute) {
                throw refuse($"column attribute '{attribute.LocalName}' is not supported");
            }
            if (ExcelDocument.HasMiscellaneousPartChildren(column)
                || column.Children().ToList().Any(child => child.NamespaceId != Spreadsheet || child.LocalName is not ("calculatedColumnFormula" or "totalsRowFormula"))) {
                throw refuse("table column XML mappings and extensions are not supported");
            }
            uint id = XlsbWorkbookMarkup.ReadUInt32(column, "id") ?? 0U;
            if (id < 1U || !ids.Add(id)) throw refuse("column ids must be unique and at least 1");
            string? header = headerRows == 1U ? CellText(context.Sheet, firstRow, sheetColumn) : null;
            string caption = ColumnCaption(column, header);
            if (caption.Length < 1 || caption.Length > MaximumNameLength || !captions.Add(caption)) {
                throw refuse("column names must be unique and have 1 to 255 characters");
            }
            if (header != null && !string.Equals(header, caption, StringComparison.Ordinal)) {
                throw refuse($"the header cell of column '{caption}' does not hold the column name");
            }

            string function = column.Attribute("totalsRowFunction") ?? "none";
            int functionIndex = Array.IndexOf(TotalsFunctionTokens, function);
            if (functionIndex < 0) throw refuse($"totals row function '{function}' is invalid");
            uint ilta = (uint)functionIndex;
            string? total = column.Attribute("totalsRowLabel");
            OfficeXmlNode totalsFormula = column.Child(Spreadsheet, "totalsRowFormula");
            if (ilta == 9U ? total != null || totalsFormula.IsNone : totalsFormula.Exists) {
                throw refuse($"column '{caption}' must pair a custom totals function with exactly one totals formula and no label");
            }
            if (total != null) {
                if (total.Length > MaximumTotalLabelLength) throw refuse("a totals label exceeds 8189 characters");
                if (totalsRows == 1U && !string.Equals(CellText(context.Sheet, lastRow, sheetColumn), total, StringComparison.Ordinal)) {
                    throw refuse($"the totals cell of column '{caption}' does not hold its label");
                }
            }

            var records = new List<XlsbGeneratedRecord>(4);
            using (var payload = new MemoryStream(40 + caption.Length * 2)) {
                XlsbPayloadWriter.WriteUInt32(payload, id);
                XlsbPayloadWriter.WriteUInt32(payload, ilta);
                // The record can't name a header format while the table shows its header row, whose cells carry the format themselves.
                XlsbPayloadWriter.WriteUInt32(payload, headerRows == 1U ? NoDxf : ReadFormat(column, ColumnFormats[0], context.Document));
                XlsbPayloadWriter.WriteUInt32(payload, ReadFormat(column, ColumnFormats[1], context.Document));
                XlsbPayloadWriter.WriteUInt32(payload, ReadFormat(column, ColumnFormats[2], context.Document));
                XlsbPayloadWriter.WriteUInt32(payload, 0U);    // idqsif
                XlsbPayloadWriter.WriteNullableWideString(payload, null); // stName is NULL for LTRANGE tables
                XlsbPayloadWriter.WriteNullableWideString(payload, caption);
                XlsbPayloadWriter.WriteNullableWideString(payload, total);
                XlsbPayloadWriter.WriteNullableWideString(payload, headerRows == 1U ? null : ReadCellStyle(column, CellStyles[0], refuse));
                XlsbPayloadWriter.WriteNullableWideString(payload, ReadCellStyle(column, CellStyles[1], refuse));
                XlsbPayloadWriter.WriteNullableWideString(payload, ReadCellStyle(column, CellStyles[2], refuse));
                records.Add(new XlsbGeneratedRecord(BrtBeginListCol, payload.ToArray()));
            }
            OfficeXmlNode calculated = column.Child(Spreadsheet, "calculatedColumnFormula");
            if (calculated.Exists) records.Add(CreateFormulaRecord(context, tableName, BrtListCCFmla, calculated, $"calculated column '{caption}'", refuse));
            if (totalsFormula.Exists) records.Add(CreateFormulaRecord(context, tableName, BrtListTrFmla, totalsFormula, $"totals row of column '{caption}'", refuse));
            records.Add(new XlsbGeneratedRecord(BrtEndListCol, Array.Empty<byte>()));
            return records;
        }

        private static XlsbGeneratedRecord CreateFormulaRecord(XlsbWorksheetFeatureContext context, string tableName, int type, OfficeXmlNode formula, string purpose,
            Func<string, NotSupportedException> refuse) {
            if (ExcelBinaryMarkup.HasUnsupportedScalarContent(formula)
                || XlsbOpenXmlAttributeValidator.FindUnsupported(formula, new[] { "array" }).HasValue) {
                throw refuse($"the {purpose} formula carries unsupported attributes");
            }
            bool array = XlsbWorkbookMarkup.ReadBoolean(formula, "array") == true;
            // Inside a table definition an unqualified reference such as [@Amount] belongs to this table; PtgList names it.
            string text = formula.InnerText;
            if (text.IndexOf('[') >= 0) {
                try {
                    text = ExcelFormulaSyntaxTree.Parse(text).RewriteStructuredReferences((name, selector) => (name ?? tableName) + selector);
                } catch (ArgumentException) {
                    // The encoder reports formulas it cannot parse.
                }
            }
            byte[] encoded = context.EncodeFormula(text, "table " + purpose,
                array ? ExcelNativeFormulaOperandTypes.Array : ExcelNativeFormulaOperandTypes.Value);
            var payload = new byte[1 + encoded.Length];
            payload[0] = array ? (byte)0x02 : (byte)0x00; // fArray is bit 1
            Buffer.BlockCopy(encoded, 0, payload, 1, encoded.Length);
            return new XlsbGeneratedRecord(type, payload);
        }

        private static string? ReadCellStyle(OfficeXmlNode element, string attribute, Func<string, NotSupportedException> refuse) {
            string? name = element.Attribute(attribute);
            return string.IsNullOrEmpty(name) ? null : name!.Length <= MaximumNameLength ? name : throw refuse("a cell style name exceeds 255 characters");
        }

        private static byte[] CreateStyle(OfficeXmlNode style, Func<string, NotSupportedException> refuse) {
            string? name = null;
            ushort flags = 0;
            if (style.Exists) {
                if (style.FirstChild.Exists || ExcelDocument.HasMiscellaneousPartChildren(style) || XlsbOpenXmlAttributeValidator.FindUnsupported(style, StyleAttributes).HasValue) {
                    throw refuse("the table style info carries unsupported content");
                }
                name = style.Attribute("name");
                if (name?.Length == 0) name = null;
                if (name?.Length > MaximumNameLength) throw refuse("the table style name exceeds 255 characters");
                if (XlsbWorkbookMarkup.ReadBoolean(style, "showFirstColumn") == true) flags |= 0x01;
                if (XlsbWorkbookMarkup.ReadBoolean(style, "showLastColumn") == true) flags |= 0x02;
                if (XlsbWorkbookMarkup.ReadBoolean(style, "showRowStripes") == true) flags |= 0x04;
                if (XlsbWorkbookMarkup.ReadBoolean(style, "showColumnStripes") == true) flags |= 0x08;
            }
            using var payload = new MemoryStream(6 + (name?.Length ?? 0) * 2);
            XlsbPayloadWriter.WriteUInt16(payload, flags);
            XlsbPayloadWriter.WriteNullableWideString(payload, name);
            return payload.ToArray();
        }

        internal static string ColumnCaption(OfficeXmlNode column, string? header) {
            string stored = column.Attribute("name") ?? string.Empty;
            // Older files could store a literal escape token verbatim. Only the matching header confirms it.
            return string.Equals(stored, header, StringComparison.Ordinal) ? stored : Utilities.ExcelSanitizer.DecodeXString(stored);
        }

        internal static string CellText(ExcelSheet sheet, int row, int column) {
            ExcelGridCell? cell = sheet.TryGetExistingCell(row, column);
            return cell == null ? string.Empty : sheet.GetCellText(cell);
        }

        private static bool IsRelationshipId(OfficeXmlAttribute attribute) =>
            attribute.LocalName == "id"
            && attribute.NamespaceUri == "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        private static byte[] UInt32Payload(uint value) {
            using var payload = new MemoryStream(4);
            XlsbPayloadWriter.WriteUInt32(payload, value);
            return payload.ToArray();
        }
    }
}
