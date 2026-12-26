using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>Translates External Link parts (MS-XLSB 2.1.7.25) to and from SpreadsheetML externalLink parts.</summary>
    internal static class XlsbExternalLinkCodec {
        internal const string ContentType = "application/vnd.ms-excel.externalLink";
        internal const string ProjectedContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";
        internal const string RelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "externalLink";

        private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private const string AlternateLinks = "http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021";
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        private const int BrtACBegin = 37, BrtACEnd = 38, BrtSupTabs = 359, BrtBeginSupBook = 360, BrtExternTableStart = 363, BrtExternTableEnd = 364,
            BrtExternRowHdr = 366, BrtExternCellBlank = 367, BrtExternCellReal = 368, BrtExternCellBool = 369, BrtExternCellError = 370, BrtExternCellString = 371,
            BrtSupNameStart = 577, BrtSupNameValueStart = 578, BrtSupNameValueEnd = 579, BrtSupNameNum = 580, BrtSupNameErr = 581, BrtSupNameSt = 582,
            BrtSupNameNil = 583, BrtSupNameBool = 584, BrtSupNameFmla = 585, BrtSupNameBits = 586, BrtSupNameEnd = 587, BrtEndSupBook = 588,
            BrtExternalLinksAlternateUrls = 5108;
        private const int WorkbookLink = 0, DdeLink = 1, OleLink = 2;
        private const int MaximumText = 32_767, MaximumSmallRow = 65_536, MaximumSmallColumn = 256;
        private const string BuiltInPrefix = "_xlnm.";
        private static readonly byte[] Excel2010OrLater = { 1, 0, 0, 0x10, 0, 0x80 };

        #region Reading

        /// <summary>Decodes a link, or throws <see cref="InvalidDataException"/> for content the projection can't hold.</summary>
        internal static XlsbExternalLink Read(IReadOnlyList<XlsbRecord> records, XlsbImportOptions options) {
            if (records.Count < 2 || records[0].Type != BrtBeginSupBook || records[records.Count - 1].Type != BrtEndSupBook) {
                throw new InvalidDataException("The link has no BrtBeginSupBook/BrtEndSupBook boundaries.");
            }
            var begin = new XlsbBinaryCursor(records[0].Data);
            int kind = begin.ReadUInt16();
            string? first = XlsbBinaryValueReader.ReadNullableWideString(begin, MaximumText, options);
            string? second = XlsbBinaryValueReader.ReadNullableWideString(begin, MaximumText, options);
            if (kind > OleLink || string.IsNullOrEmpty(first)) throw new InvalidDataException("The link has no valid type or target.");

            var state = new ReadState(options, kind);
            for (int index = 1; index < records.Count - 1; index++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                state.Read(records[index]);
            }
            state.EndTable();

            using var output = new MemoryStream();
            using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false })) {
                writer.WriteStartDocument(true);
                writer.WriteStartElement("externalLink", Main);
                if (state.Alternate != null) {
                    writer.WriteAttributeString("xmlns", "mc", null, Compatibility);
                    writer.WriteAttributeString("xmlns", "xxl21", null, AlternateLinks);
                    writer.WriteAttributeString("Ignorable", Compatibility, "xxl21");
                }
                writer.WriteStartElement(kind == WorkbookLink ? "externalBook" : kind == DdeLink ? "ddeLink" : "oleLink", Main);
                if (kind != DdeLink) writer.WriteAttributeString("r", "id", OfficeRelationships, first);
                if (kind == OleLink) writer.WriteAttributeString("progId", second ?? string.Empty);
                if (kind == DdeLink) {
                    writer.WriteAttributeString("ddeService", ExcelSanitizer.EncodeAttributeXString(first!));
                    writer.WriteAttributeString("ddeTopic", ExcelSanitizer.EncodeAttributeXString(second ?? string.Empty));
                }
                state.Write(writer);
                writer.WriteEndElement();
                writer.WriteEndElement();
            }
            return new XlsbExternalLink(output.ToArray(), kind == WorkbookLink, state.SheetNames, state.Names.Select(static name => (name.Name, name.Sheet)).ToArray());
        }

        private sealed class ReadState {
            private readonly XlsbImportOptions _options;
            private readonly int _kind;
            private readonly List<(uint Sheet, bool RefreshError, List<(uint Row, List<Value> Cells)> Rows)> _tables = new();
            private Item? _item;
            private bool _inTable;

            internal ReadState(XlsbImportOptions options, int kind) {
                _options = options;
                _kind = kind;
            }

            internal string[] SheetNames { get; private set; } = Array.Empty<string>();
            internal List<Item> Names { get; } = new();
            internal string[]? Alternate { get; private set; }

            internal void Read(XlsbRecord record) {
                var cursor = new XlsbBinaryCursor(record.Data);
                switch (record.Type) {
                    case BrtACBegin:
                    case BrtACEnd:
                        break;
                    case BrtExternalLinksAlternateUrls:
                        Alternate = Enumerable.Range(0, 4).Select(_ => XlsbBinaryValueReader.ReadNullableWideString(cursor, MaximumText, _options) ?? string.Empty).ToArray();
                        break;
                    case BrtSupTabs: {
                        uint count = cursor.ReadUInt32();
                        if (count >= ushort.MaxValue || count > cursor.Remaining / 4) throw Damaged(record);
                        SheetNames = Enumerable.Range(0, (int)count).Select(_ => cursor.ReadWideString(_options, MaximumText)).ToArray();
                        break;
                    }
                    case BrtSupNameStart:
                        if (_item != null) throw Damaged(record);
                        _item = new Item(cursor.ReadWideString(_options, MaximumText));
                        break;
                    case BrtSupNameFmla: {
                        uint size = cursor.ReadUInt32();
                        if (size != cursor.Remaining) throw Damaged(record);
                        if (size != 0) Current(record).Formula = ReadFormula(cursor, SheetNames);
                        break;
                    }
                    case BrtSupNameBits: {
                        Item item = Current(record);
                        item.Flags = cursor.ReadUInt16();
                        uint sheet = cursor.ReadUInt32();
                        if (_kind != WorkbookLink) break;
                        if (sheet > SheetNames.Length) throw Damaged(record);
                        item.Sheet = (int)sheet - 1;
                        if ((item.Flags & 0x01) != 0) item.Name = BuiltInPrefix + item.Name;
                        break;
                    }
                    case BrtSupNameValueStart: {
                        Item item = Current(record);
                        item.Rows = cursor.ReadUInt32();
                        item.Columns = cursor.ReadUInt32();
                        // The projection has no place for the values Excel 2010 and later keep for OLE items.
                        if (_kind != DdeLink || item.Rows == 0 || item.Columns == 0) throw Damaged(record);
                        break;
                    }
                    case BrtSupNameNum:
                        Current(record).Values.Add(new Value(0, "n", Text(cursor.ReadDouble())));
                        break;
                    case BrtSupNameBool:
                        Current(record).Values.Add(new Value(0, "b", cursor.ReadByte() != 0 ? "1" : "0"));
                        break;
                    case BrtSupNameErr:
                        Current(record).Values.Add(new Value(0, "e", ErrorText(cursor.ReadByte(), record)));
                        break;
                    case BrtSupNameSt:
                        Current(record).Values.Add(new Value(0, "str", cursor.ReadWideString(_options, MaximumText)));
                        break;
                    case BrtSupNameNil:
                        Current(record).Values.Add(new Value(0, "nil", string.Empty));
                        break;
                    case BrtSupNameValueEnd:
                        if (Current(record).Values.Count != (long)_item!.Rows * _item.Columns) throw Damaged(record);
                        break;
                    case BrtSupNameEnd:
                        Names.Add(Current(record));
                        _item = null;
                        break;
                    case BrtExternTableStart: {
                        uint sheet = cursor.ReadUInt32();
                        if (_inTable || sheet >= SheetNames.Length) throw Damaged(record);
                        _tables.Add((sheet, (cursor.ReadByte() & 0x01) != 0, new List<(uint, List<Value>)>()));
                        _inTable = true;
                        break;
                    }
                    case BrtExternTableEnd:
                        _inTable = false;
                        break;
                    case BrtExternRowHdr: {
                        uint row = cursor.ReadUInt32();
                        if (!_inTable || row >= ExcelA1.MaxRows) throw Damaged(record);
                        _tables[_tables.Count - 1].Rows.Add((row, new List<Value>()));
                        break;
                    }
                    case BrtExternCellBlank:
                    case BrtExternCellReal:
                    case BrtExternCellBool:
                    case BrtExternCellError:
                    case BrtExternCellString:
                        ReadCell(record, cursor);
                        break;
                    default:
                        throw new InvalidDataException($"The link holds record {record.Type}, which has no SpreadsheetML counterpart here.");
                }
            }

            internal void EndTable() {
                if (_item != null || _inTable) throw new InvalidDataException("The link ends inside a name or a table of cached cells.");
            }

            private void ReadCell(XlsbRecord record, XlsbBinaryCursor cursor) {
                uint column = cursor.ReadUInt32();
                var rows = _inTable ? _tables[_tables.Count - 1].Rows : null;
                if (rows == null || rows.Count == 0 || column >= ExcelA1.MaxColumns) throw Damaged(record);
                rows[rows.Count - 1].Cells.Add(record.Type switch {
                    BrtExternCellReal => new Value(column, "n", Text(cursor.ReadDouble())),
                    BrtExternCellBool => new Value(column, "b", cursor.ReadByte() != 0 ? "1" : "0"),
                    BrtExternCellError => new Value(column, "e", ErrorText(cursor.ReadByte(), record)),
                    BrtExternCellString => new Value(column, "str", cursor.ReadWideString(_options, MaximumText)),
                    _ => new Value(column, "nil", string.Empty)
                });
            }

            private Item Current(XlsbRecord record) => _item ?? throw Damaged(record);

            private static string ErrorText(byte code, XlsbRecord record) =>
                BiffErrorValue.ToText(code) is var text && ExcelErrorCode.IsLiteral(text) ? text : throw Damaged(record);

            private static InvalidDataException Damaged(XlsbRecord record) => new($"Record {record.Type} of the link at offset {record.Offset} is not valid.");

            internal void Write(XmlWriter writer) {
                if (_kind == WorkbookLink) WriteWorkbook(writer);
                else if (Names.Count != 0) WriteItems(writer);
            }

            private void WriteWorkbook(XmlWriter writer) {
                if (Alternate != null) {
                    writer.WriteStartElement("alternateUrls", AlternateLinks);
                    if (Alternate[0].Length != 0) writer.WriteAttributeString("driveId", Alternate[0]);
                    if (Alternate[1].Length != 0) writer.WriteAttributeString("itemId", Alternate[1]);
                    for (int index = 2; index < 4; index++) {
                        if (Alternate[index].Length == 0) continue;
                        writer.WriteStartElement(index == 2 ? "absoluteUrl" : "relativeUrl", AlternateLinks);
                        writer.WriteAttributeString("r", "id", OfficeRelationships, Alternate[index]);
                        writer.WriteEndElement();
                    }
                    writer.WriteEndElement();
                }
                if (SheetNames.Length != 0) {
                    writer.WriteStartElement("sheetNames", Main);
                    foreach (string name in SheetNames) {
                        writer.WriteStartElement("sheetName", Main);
                        writer.WriteAttributeString("val", ExcelSanitizer.EncodeAttributeXString(name));
                        writer.WriteEndElement();
                    }
                    writer.WriteEndElement();
                }
                if (Names.Count != 0) {
                    writer.WriteStartElement("definedNames", Main);
                    foreach (Item name in Names) {
                        writer.WriteStartElement("definedName", Main);
                        writer.WriteAttributeString("name", ExcelSanitizer.EncodeAttributeXString(name.Name));
                        if (name.Formula != null) writer.WriteAttributeString("refersTo", ExcelSanitizer.EncodeAttributeXString("=" + name.Formula));
                        if (name.Sheet >= 0) writer.WriteAttributeString("sheetId", Text(name.Sheet));
                        writer.WriteEndElement();
                    }
                    writer.WriteEndElement();
                }
                if (_tables.Count == 0) return;
                writer.WriteStartElement("sheetDataSet", Main);
                foreach (var (sheet, refreshError, rows) in _tables) {
                    writer.WriteStartElement("sheetData", Main);
                    writer.WriteAttributeString("sheetId", Text(sheet));
                    if (refreshError) writer.WriteAttributeString("refreshError", "1");
                    foreach (var (row, cells) in rows) {
                        writer.WriteStartElement("row", Main);
                        writer.WriteAttributeString("r", Text(row + 1));
                        foreach (Value cell in cells) {
                            writer.WriteStartElement("cell", Main);
                            writer.WriteAttributeString("r", ExcelA1.ColumnIndexToLetters((int)cell.Column + 1) + Text(row + 1));
                            if (cell.Type is not ("n" or "nil")) writer.WriteAttributeString("t", cell.Type);
                            if (cell.Type != "nil") WriteValue(writer, "v", cell);
                            writer.WriteEndElement();
                        }
                        writer.WriteEndElement();
                    }
                    writer.WriteEndElement();
                }
                writer.WriteEndElement();
            }

            private void WriteItems(XmlWriter writer) {
                bool dde = _kind == DdeLink;
                writer.WriteStartElement(dde ? "ddeItems" : "oleItems", Main);
                foreach (Item item in Names) {
                    writer.WriteStartElement(dde ? "ddeItem" : "oleItem", Main);
                    writer.WriteAttributeString("name", ExcelSanitizer.EncodeAttributeXString(item.Name));
                    if (dde && (item.Flags & 0x08) != 0) writer.WriteAttributeString("ole", "1");
                    if (!dde && (item.Flags & 0x20) != 0) writer.WriteAttributeString("icon", "1");
                    if ((item.Flags & 0x02) != 0) writer.WriteAttributeString("advise", "1");
                    if ((item.Flags & 0x04) != 0) writer.WriteAttributeString("preferPic", "1");
                    if (item.Values.Count != 0) {
                        writer.WriteStartElement("values", Main);
                        if (item.Rows != 1) writer.WriteAttributeString("rows", Text(item.Rows));
                        if (item.Columns != 1) writer.WriteAttributeString("cols", Text(item.Columns));
                        foreach (Value value in item.Values) {
                            writer.WriteStartElement("value", Main);
                            if (value.Type != "n") writer.WriteAttributeString("t", value.Type);
                            WriteValue(writer, "val", value);
                            writer.WriteEndElement();
                        }
                        writer.WriteEndElement();
                    }
                    writer.WriteEndElement();
                }
                writer.WriteEndElement();
            }

            private static void WriteValue(XmlWriter writer, string element, Value value) {
                writer.WriteStartElement(element, Main);
                string text = value.Type == "str" ? ExcelSanitizer.EncodeXString(value.Text) : value.Text;
                if (text.Length != 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[text.Length - 1]))) writer.WriteAttributeString("xml", "space", null, "preserve");
                writer.WriteString(text);
                writer.WriteEndElement();
            }
        }

        private static string ReadFormula(XlsbBinaryCursor cursor, string[] sheets) {
            byte token = cursor.ReadByte();
            if (token is not (0x3A or 0x3B or 0x3C or 0x3D)) return "#REF!";
            int first = cursor.ReadInt16(), last = cursor.ReadInt16();
            if (first >= sheets.Length || last >= sheets.Length) throw new InvalidDataException("A name of the link refers to a sheet it does not list.");
            if (token is 0x3C or 0x3D || first < 0 || last < 0) return "#REF!";
            string sheet = first == last ? sheets[first] : sheets[first] + ":" + sheets[last];
            bool area = token == 0x3B;
            int firstRow = cursor.ReadUInt16(), lastRow = area ? cursor.ReadUInt16() : firstRow;
            int firstColumn = cursor.ReadUInt16(), lastColumn = area ? cursor.ReadUInt16() : firstColumn;
            string reference = Cell(firstRow, firstColumn);
            return (ExcelDocument.SheetNameNeedsQuotes(sheet) ? ExcelChartUtils.QuoteSheetName(sheet) : sheet) + "!" + (area ? reference + ":" + Cell(lastRow, lastColumn) : reference);

            static string Cell(int row, int column) => ((column & 0x4000) != 0 ? string.Empty : "$") + ExcelA1.ColumnIndexToLetters((column & 0x3FFF) + 1)
                + ((column & 0x8000) != 0 ? string.Empty : "$") + Text(row + 1);
        }

        private static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);
        private static string Text(double value) => value.ToString("R", CultureInfo.InvariantCulture);

        private sealed class Item {
            internal Item(string name) => Name = name;
            internal string Name { get; set; }
            internal string? Formula { get; set; }
            internal ushort Flags { get; set; }
            internal int Sheet { get; set; } = -1;
            internal uint Rows { get; set; }
            internal uint Columns { get; set; }
            internal List<Value> Values { get; } = new();
        }

        private readonly record struct Value(uint Column, string Type, string Text);

        #endregion

        #region Writing

        /// <summary>Encodes an externalLink element. Content without a BIFF12 counterpart is refused or reported as left out.</summary>
        internal static byte[] Write(OfficeXmlNode root) {
            OfficeXmlNode link = root.FirstChild;
            while (link.Exists && link.NamespaceId != Spreadsheet) link = link.NextSibling;
            if (link.IsNone || !link.NextSibling.IsNone && !link.NextSibling.Is(Spreadsheet, "extLst")) throw new NotSupportedException("Native XLSB generation can't read an external link's type.");
            using var output = new MemoryStream();
            switch (link.LocalName) {
                case "externalBook":
                    WriteBegin(output, WorkbookLink, RequiredId(link), null);
                    WriteWorkbook(output, link);
                    break;
                case "ddeLink":
                    WriteBegin(output, DdeLink, Attribute(link, "ddeService"), Attribute(link, "ddeTopic"));
                    WriteItems(output, link.Child(Spreadsheet, "ddeItems"), dde: true);
                    break;
                case "oleLink":
                    WriteBegin(output, OleLink, RequiredId(link), Attribute(link, "progId"));
                    WriteItems(output, link.Child(Spreadsheet, "oleItems"), dde: false);
                    break;
                default:
                    throw new NotSupportedException($"Native XLSB generation does not support an external link of type '{link.LocalName}'.");
            }
            XlsbRecordWriter.Write(output, BrtEndSupBook);
            return output.ToArray();
        }

        private static void WriteBegin(Stream output, ushort kind, string first, string? second) => WriteRecord(output, BrtBeginSupBook, payload => {
            XlsbPayloadWriter.WriteUInt16(payload, kind);
            XlsbPayloadWriter.WriteWideString(payload, first);
            XlsbPayloadWriter.WriteNullableWideString(payload, second);
        });

        private static void WriteWorkbook(Stream output, OfficeXmlNode book) {
            foreach (OfficeXmlNode child in book.Children()) {
                if (child.LocalName == "alternateUrls") WriteAlternateUrls(output, child);
                else if (child.NamespaceId != Spreadsheet || child.LocalName is not ("sheetNames" or "definedNames" or "sheetDataSet"))
                    throw new NotSupportedException($"Native XLSB generation does not support external link content '{child.LocalName}'.");
            }
            string[] sheets = SheetNames(book);
            WriteRecord(output, BrtSupTabs, payload => {
                XlsbPayloadWriter.WriteUInt32(payload, (uint)sheets.Length);
                foreach (string sheet in sheets) XlsbPayloadWriter.WriteWideString(payload, sheet);
            });
            foreach (OfficeXmlNode name in book.Child(Spreadsheet, "definedNames").Children(Spreadsheet, "definedName")) {
                string text = Attribute(name, "name");
                bool builtIn = text.StartsWith(BuiltInPrefix, StringComparison.OrdinalIgnoreCase);
                uint? sheet = XlsbWorkbookMarkup.ReadUInt32(name, "sheetId");
                if (sheet >= sheets.Length) throw new NotSupportedException($"The external name '{text}' belongs to a sheet that its link does not list.");
                WriteRecord(output, BrtSupNameStart, payload => XlsbPayloadWriter.WriteWideString(payload, builtIn ? text.Substring(BuiltInPrefix.Length) : text));
                byte[] formula = EncodeFormula(name.Attribute("refersTo") is string refersTo ? ExcelSanitizer.DecodeXString(refersTo) : null, text, sheets);
                WriteRecord(output, BrtSupNameFmla, payload => {
                    XlsbPayloadWriter.WriteUInt32(payload, (uint)formula.Length);
                    payload.Write(formula, 0, formula.Length);
                });
                WriteBits(output, builtIn ? (ushort)1 : (ushort)0, sheet + 1U ?? 0U, item: false);
                XlsbRecordWriter.Write(output, BrtSupNameEnd);
            }
            foreach (OfficeXmlNode table in book.Child(Spreadsheet, "sheetDataSet").Children(Spreadsheet, "sheetData")) WriteTable(output, table, sheets);
        }

        internal static string[] SheetNames(OfficeXmlNode book) =>
            book.Child(Spreadsheet, "sheetNames").Children(Spreadsheet, "sheetName").ToList().Select(static name => Attribute(name, "val")).ToArray();

        /// <summary>The names a formula can refer to by position: defined names of a workbook, or items of a DDE or OLE link.</summary>
        internal static IReadOnlyList<(string Name, int Sheet)> Names(OfficeXmlNode link) {
            (string list, string item) = link.LocalName switch {
                "ddeLink" => ("ddeItems", "ddeItem"),
                "oleLink" => ("oleItems", "oleItem"),
                _ => ("definedNames", "definedName")
            };
            return link.Child(Spreadsheet, list).Children(Spreadsheet, item).ToList()
                .Select(static node => (Attribute(node, "name"), (int?)XlsbWorkbookMarkup.ReadUInt32(node, "sheetId") ?? -1)).ToArray();
        }

        private static void WriteAlternateUrls(Stream output, OfficeXmlNode node) {
            string Url(string name) {
                foreach (OfficeXmlNode child in node.Children()) if (child.LocalName == name) return RequiredId(child);
                return string.Empty;
            }
            XlsbRecordWriter.Write(output, BrtACBegin, Excel2010OrLater);
            WriteRecord(output, BrtExternalLinksAlternateUrls, payload => {
                XlsbPayloadWriter.WriteWideString(payload, node.Attribute("driveId") ?? string.Empty);
                XlsbPayloadWriter.WriteWideString(payload, node.Attribute("itemId") ?? string.Empty);
                XlsbPayloadWriter.WriteWideString(payload, Url("absoluteUrl"));
                XlsbPayloadWriter.WriteWideString(payload, Url("relativeUrl"));
            });
            XlsbRecordWriter.Write(output, BrtACEnd);
        }

        private static void WriteTable(Stream output, OfficeXmlNode table, string[] sheets) {
            uint sheet = XlsbWorkbookMarkup.ReadUInt32(table, "sheetId") ?? uint.MaxValue;
            if (sheet >= sheets.Length) throw new NotSupportedException("The cached cells of an external link belong to a sheet that the link does not list.");
            WriteRecord(output, BrtExternTableStart, payload => {
                XlsbPayloadWriter.WriteUInt32(payload, sheet);
                payload.WriteByte(XlsbWorkbookMarkup.ReadBoolean(table, "refreshError") == true ? (byte)1 : (byte)0);
            });
            // The format orders cached cells by row and column.
            var rows = new SortedDictionary<int, SortedDictionary<int, OfficeXmlNode>>();
            foreach (OfficeXmlNode row in table.Children(Spreadsheet, "row")) {
                foreach (OfficeXmlNode cell in row.Children(Spreadsheet, "cell")) {
                    if (cell.Attribute("r") is not string reference || !ExcelA1.TryParseCellReferenceFast(reference, out int rowNumber, out int column)
                        || rowNumber is < 1 or > ExcelA1.MaxRows || column is < 1 or > ExcelA1.MaxColumns) {
                        throw new NotSupportedException("A cached cell of an external link has no valid address.");
                    }
                    if (!rows.TryGetValue(rowNumber, out var cells)) rows.Add(rowNumber, cells = new SortedDictionary<int, OfficeXmlNode>());
                    cells[column] = cell;
                }
            }
            foreach (var row in rows) {
                WriteRecord(output, BrtExternRowHdr, payload => XlsbPayloadWriter.WriteUInt32(payload, (uint)(row.Key - 1)));
                foreach (var cell in row.Value) {
                    WriteValue(output, cell.Value.Child(Spreadsheet, "v"), cell.Value.Attribute("t") ?? "n", cell.Key - 1);
                }
            }
            XlsbRecordWriter.Write(output, BrtExternTableEnd);
        }

        private static void WriteItems(Stream output, OfficeXmlNode items, bool dde) {
            foreach (OfficeXmlNode item in items.Children()) {
                if (!item.Is(Spreadsheet, dde ? "ddeItem" : "oleItem")) throw new NotSupportedException("Native XLSB generation does not support the cached values of an OLE link.");
                bool Flag(string name) => XlsbWorkbookMarkup.ReadBoolean(item, name) == true;
                WriteRecord(output, BrtSupNameStart, payload => XlsbPayloadWriter.WriteWideString(payload, Attribute(item, "name")));
                int flags = (Flag("advise") ? 0x02 : 0) | (Flag("preferPic") ? 0x04 : 0) | (dde ? Flag("ole") ? 0x08 : 0 : 0x10 | (Flag("icon") ? 0x20 : 0));
                WriteBits(output, (ushort)flags, 0, item: true);
                OfficeXmlNode values = item.Child(Spreadsheet, "values");
                List<OfficeXmlNode> list = values.Children(Spreadsheet, "value").ToList();
                if (list.Count != 0) {
                    uint rows = XlsbWorkbookMarkup.ReadUInt32(values, "rows") ?? 1U, columns = XlsbWorkbookMarkup.ReadUInt32(values, "cols") ?? 1U;
                    if (list.Count != (long)rows * columns) throw new NotSupportedException($"The cached values of DDE item '{Attribute(item, "name")}' don't fill their rows and columns.");
                    WriteRecord(output, BrtSupNameValueStart, payload => {
                        XlsbPayloadWriter.WriteUInt32(payload, rows);
                        XlsbPayloadWriter.WriteUInt32(payload, columns);
                    });
                    foreach (OfficeXmlNode value in list) WriteValue(output, value.Child(Spreadsheet, "val"), value.Attribute("t") ?? "n", column: null);
                    XlsbRecordWriter.Write(output, BrtSupNameValueEnd);
                }
                XlsbRecordWriter.Write(output, BrtSupNameEnd);
            }
        }

        /// <summary>Writes a cached cell in <paramref name="column"/>, or a DDE value without one.</summary>
        private static void WriteValue(Stream output, OfficeXmlNode node, string type, int? column) {
            string text = node.Exists ? node.InnerText : string.Empty;
            bool cell = column.HasValue;
            void Value(int cellRecord, int itemRecord, Action<Stream>? write) => WriteRecord(output, cell ? cellRecord : itemRecord, payload => {
                if (cell) XlsbPayloadWriter.WriteUInt32(payload, (uint)column!.Value);
                write?.Invoke(payload);
            });
            if (node.IsNone || type == "nil" || type == "n" && text.Length == 0) {
                Value(BrtExternCellBlank, BrtSupNameNil, null);
                return;
            }
            switch (type) {
                case "n" when double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number):
                    Value(BrtExternCellReal, BrtSupNameNum, payload => XlsbPayloadWriter.WriteDouble(payload, number));
                    return;
                case "b":
                    Value(BrtExternCellBool, BrtSupNameBool, payload => payload.WriteByte(text is "1" or "true" ? (byte)1 : (byte)0));
                    return;
                case "e" when ExcelErrorCode.TryGetCode(text, out byte code):
                    Value(BrtExternCellError, BrtSupNameErr, payload => payload.WriteByte(code));
                    return;
                case "str":
                    text = ExcelSanitizer.DecodeXString(text);
                    if (text.Length > MaximumText) break;
                    Value(BrtExternCellString, BrtSupNameSt, payload => XlsbPayloadWriter.WriteWideString(payload, text));
                    return;
            }
            XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.ExternalLink, null, $"Native XLSB generation can't store '{(text.Length > 40 ? text.Substring(0, 40) : text)}' as a cached value of an external link.");
            Value(BrtExternCellBlank, BrtSupNameNil, null);
        }

        // An external name keeps only a reference, or #REF! for anything else (2.4.819).
        private static byte[] EncodeFormula(string? refersTo, string name, string[] sheets) {
            if (string.IsNullOrWhiteSpace(refersTo)) return Array.Empty<byte>();
            byte[] deleted = { 0x1C, 0x17 };
            string text = refersTo!.Trim().TrimStart('=');
            if (text.EndsWith("#REF!", StringComparison.OrdinalIgnoreCase)) return deleted;
            if (ExcelReference.TryParse(text, out ExcelReference? reference) && reference!.IsQualified && TryFindSheets(reference.Qualifier!, sheets, out int first, out int last)) {
                reference.GetBounds(out int firstRow, out int firstColumn, out int lastRow, out int lastColumn);
                if (reference.Kind is ExcelReferenceKind.Cell or ExcelReferenceKind.Range && lastRow <= MaximumSmallRow && lastColumn <= MaximumSmallColumn) {
                    bool cell = reference.Kind == ExcelReferenceKind.Cell;
                    using var output = new MemoryStream();
                    output.WriteByte(cell ? (byte)0x3A : (byte)0x3B);
                    XlsbPayloadWriter.WriteUInt16(output, (ushort)first);
                    XlsbPayloadWriter.WriteUInt16(output, (ushort)last);
                    XlsbPayloadWriter.WriteUInt16(output, (ushort)(firstRow - 1));
                    if (!cell) XlsbPayloadWriter.WriteUInt16(output, (ushort)(lastRow - 1));
                    // The relative flags belong to the coordinates, which GetBounds puts in order.
                    ExcelReferencePoint start = reference.Start, end = cell ? start : reference.End;
                    bool swapRows = start.Row > end.Row, swapColumns = start.Column > end.Column;
                    XlsbPayloadWriter.WriteUInt16(output, Column(firstColumn, (swapColumns ? end : start).ColumnAbsolute, (swapRows ? end : start).RowAbsolute));
                    if (!cell) XlsbPayloadWriter.WriteUInt16(output, Column(lastColumn, (swapColumns ? start : end).ColumnAbsolute, (swapRows ? start : end).RowAbsolute));
                    return output.ToArray();
                }
            }
            XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.ExternalLink, null, $"The format can't store what the external name '{name}' refers to: {text}.");
            return deleted;

            static ushort Column(int column, bool columnAbsolute, bool rowAbsolute) =>
                (ushort)(column - 1 | (columnAbsolute ? 0 : 0x4000) | (rowAbsolute ? 0 : 0x8000));
        }

        internal static bool TryFindSheets(string qualifier, IReadOnlyList<string> sheets, out int first, out int last) {
            first = last = SheetNameLookup.IndexOf(sheets, ExcelReference.NormalizeQualifierForComparison(qualifier));
            if (first >= 0) return true;
            if (!ExcelReference.TryGetThreeDimensionalSheetRange(qualifier, out string start, out string end)) return false;
            first = SheetNameLookup.IndexOf(sheets, start);
            last = SheetNameLookup.IndexOf(sheets, end);
            if (first > last) (first, last) = (last, first);
            return first >= 0;
        }

        private static void WriteBits(Stream output, ushort flags, uint sheet, bool item) => WriteRecord(output, BrtSupNameBits, payload => {
            XlsbPayloadWriter.WriteUInt16(payload, flags);
            XlsbPayloadWriter.WriteUInt32(payload, sheet);
            payload.WriteByte(item ? (byte)1 : (byte)0);
        });

        private static void WriteRecord(Stream output, int type, Action<Stream> write) {
            using var payload = new MemoryStream();
            write(payload);
            XlsbRecordWriter.Write(output, type, payload.ToArray());
        }

        private static string Attribute(OfficeXmlNode node, string name) => ExcelSanitizer.DecodeXString(node.Attribute(name) ?? string.Empty);

        private static string RequiredId(OfficeXmlNode node) => node.Attribute(OfficeXmlNamespaces.Relationships, "id") is { Length: > 0 } id ? id
            : throw new NotSupportedException("An external link has no target.");

        #endregion
    }
}
