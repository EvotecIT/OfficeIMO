using OfficeIMO.Excel.OpenXml;
using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.LegacyXls.Biff;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;
using Extension = OfficeIMO.Excel.Xlsb.Biff12.XlsbRecordTree.Extension;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// Translates PivotCache Definition and PivotCache Records parts (MS-XLSB 2.1.7.38 and 2.1.7.39) to and from SpreadsheetML.
    /// Caches of worksheet data are covered; external and multidimensional sources are not.
    /// </summary>
    internal sealed class XlsbPivotCacheCodec {
        internal const string DefinitionContentType = "application/vnd.ms-excel.pivotCacheDefinition";
        internal const string RecordsContentType = "application/vnd.ms-excel.pivotCacheRecords";
        internal const string ProjectedDefinitionContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
        internal const string ProjectedRecordsContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";
        internal const string DefinitionRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "pivotCacheDefinition";
        internal const string RecordsRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "pivotCacheRecords";
        private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string BuiltInPrefix = "_xlnm.";
        private const string DateFormat = "yyyy-MM-ddTHH:mm:ss";
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private const int BrtPCDIMissing = 20, BrtPCDIIndex = 26, BrtPCDIAMissing = 27, BrtPCDIADatetime = 32, BrtPCRRecord = 33, BrtPCRRecordDt = 34,
            BrtBeginPCDIRun = 191, BrtEndPCDIRun = 192, BrtBeginPivotCacheRecords = 193, BrtEndPivotCacheRecords = 194;
        // The items in the order of their record types, from BrtPCDIMissing and, with item settings, from BrtPCDIAMissing.
        private static readonly string[] ItemNames = { "m", "n", "b", "e", "s", "d", "x" };
        private static readonly string[] GroupUnits = { "range", "seconds", "minutes", "hours", "days", "months", "quarters", "years" };

        private readonly XlsbRecordTree _tree;
        private readonly ExcelDateSystem _dates;

        private XlsbCellReadBudget? _definitionItems;
        // The formula of the calculated field or item at hand, and those read so far.
        private XlsbPivotFormula? _formula;
        private readonly List<XlsbPivotFormula> _formulas = new();
        private XlsbPivotFormula.Fields? _fields;

        private XlsbPivotCacheCodec(XlsbRecordTree tree, ExcelDateSystem dates) {
            _tree = tree;
            _dates = dates;
        }

        #region Definition

        /// <summary>Encodes a pivotCacheDefinition. Throws <see cref="NotSupportedException"/> for a source or setting without a record.</summary>
        internal static byte[] WriteDefinition(byte[] markup, ExcelDateSystem dates, long maximumBytes) {
            var tree = new XlsbRecordTree();
            new XlsbPivotCacheCodec(tree, dates).Definition(XlsbWorksheetMarkup.Parse(markup));
            return tree.ToArray(maximumBytes);
        }

        /// <summary>Decodes a PivotCache Definition part. Throws <see cref="InvalidDataException"/> for content the element can't hold.</summary>
        internal static byte[] ReadDefinition(IReadOnlyList<XlsbRecord> records, ExcelDateSystem dates, XlsbImportOptions options, out int skippedExtensions) {
            var tree = new XlsbRecordTree(records, options);
            OfficeXmlNode definition = XlsbWorksheetMarkup.CreateRoot("pivotCacheDefinition");
            new XlsbPivotCacheCodec(tree, dates).Definition(definition);
            skippedExtensions = tree.SkippedExtensions;
            return definition.OuterXml();
        }

        private void Definition(OfficeXmlNode definition) => _tree.Root(definition, 179, 180, static cache => {
            cache.Number("refreshedVersion", 1, 0);
            cache.Number("minRefreshableVersion", 1, 0);
            cache.Number("createdVersion", 1, 0);
            cache.Flag("saveData", true);
            cache.Flag("invalid", false);
            cache.Flag("refreshOnLoad", false);
            cache.Flag("optimizeMemory", false);
            cache.Flag("enableRefresh", true);
            cache.Flag("backgroundQuery", false);
            cache.Flag("upgradeOnRefresh", false);
            cache.Refuse(1, "tupleCache");
            cache.Number("missingItemsLimit", 4, -1, signed: true);
            RefreshedDate(cache);
            bool refreshedBy = cache.HasFlag("refreshedBy");
            cache.HasFlag("r:id");
            cache.Flag("supportSubquery", false);
            cache.Flag("supportAdvancedDrill", false);
            cache.Unused(4);
            cache.Number("recordCount", 4, 0);
            cache.Text("refreshedBy");
            cache.Text("r:id");
            if (!refreshedBy) cache.Padding(4);
        }, cache => {
            _fields = new XlsbPivotFormula.Fields(cache);
            _tree.Each(cache, "cacheSource", 185, 186, static source => {
                source.Choice("type", 4, new[] { "worksheet" }, string.Empty);
                source.Number("connectionId", 4, 0);
            }, source => _tree.Each(source, "worksheetSource", 187, 188, SourceFields));
            _tree.Collection(cache, "cacheFields", "cacheField", 181, 182, fields => _tree.Each(fields, "cacheField", 183, 184, field => {
                field.Flag("serverField", false);
                field.NotFlag("uniqueList", true);
                field.Flag("databaseField", true);
                field.HasFlag("caption");
                field.Flag("memberPropertyField", false);
                field.Unused(3);
                bool calculated = field.HasFlag("formula");
                field.Refuse(1, "propertyName");
                field.Unused(6);
                field.Number("numFmtId", 4, 0);
                field.Number("sqlType", 2, 0, signed: true);
                field.Number("hierarchy", 4, 0);
                field.Number("level", 4, 0);
                field.Refuse(16, "mappingCount");
                field.Refuse(16, "mappingCount");
                field.RequiredText("name");
                field.Text("caption");
                _formula = calculated ? Formula(field) : null;
            }, FieldContent));
            _tree.Collection(cache, "calculatedItems", "calculatedItem", 243, 244, items => _tree.Each(items, "calculatedItem", 245, 246, item => {
                if (item.Reading) item.ReadUnsigned(4); // unused
                else item.WriteUnsigned(uint.MaxValue, 4);
                _formula = Formula(item);
            }, item => {
                XlsbPivotFormula formula = _formula!;
                XlsbPivotTableCodec.Area(_tree, item);
                Names(formula);
            }));
            foreach (XlsbPivotFormula formula in _formulas) formula.Finish();
            _tree.Extensions(cache, XlsbWriteLoss.Codes.PivotTable, null,
                new Extension(ExcelExtensionUris.PivotCacheId, XlsbPivotTableCodec.Excel2010, "x14", "pivotCacheDefinition", XlsbPivotTableCodec.Version2010, 1066, 1067, static fields => {
                    fields.Flag("slicerData", false);
                    fields.Flag("supportSubqueryCalcMem", false);
                    fields.Flag("supportSubqueryNonVisual", false);
                    fields.Flag("supportAddCalcMems", false);
                    fields.Unused(4);
                    fields.Number("pivotCacheId", 4, 0);
                }),
                new Extension(ExcelExtensionUris.PivotCacheVersionInfo, "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo", "xxpvi", "cacheVersionInfo", 0x0002_0041, 5111, 5112, static _ => { }, hasHeader: false) {
                    Texts = new[] { ("requiredFeature", 5113), ("lastRefreshFeature", 5114) }
                },
                new Extension(ExcelExtensionUris.PivotCacheDataSourceClean, "http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean", "xlpdsc", "dataSourceClean", 0x0002_0054, 5153, 0, static clean => {
                    if (clean.Reading) clean.Element.SetInnerText(clean.ReadUnsigned(1) != 0U ? "1" : "0");
                    else clean.WriteUnsigned(clean.Element.InnerText.Trim() is "1" or "true" ? 1U : 0U, 1);
                }, hasHeader: false));
        });

        private XlsbPivotFormula Formula(XlsbRecordFields fields) {
            if (!fields.Reading) return XlsbPivotFormula.Write(fields, _fields!);
            _formulas.Add(XlsbPivotFormula.Read(fields, _fields!));
            return _formulas[_formulas.Count - 1];
        }

        private void Names(XlsbPivotFormula? formula) {
            if (_tree.Reading) formula?.ReadNames(_tree);
            else formula?.WriteNames(_tree);
        }

        private static void RefreshedDate(XlsbRecordFields cache) {
            const string name = "refreshedDate", iso = "refreshedDateIso";
            if (!cache.Reading && cache.Attribute(name) == null && cache.Attribute(iso) is string text) {
                cache.WriteDouble(ExcelDateSystemConverter.ToSerial(ParseDate(text), ExcelDateSystem.NineteenHundred));
                return;
            }
            cache.Ignore(iso);
            cache.Double(name, 0D);
        }

        private static void SourceFields(XlsbRecordFields source) {
            const string sheet = "sheet", relationship = "r:id", name = "name";
            if (source.Reading) {
                bool named = source.ReadUnsigned(1) != 0, builtIn = source.ReadUnsigned(1) != 0;
                source.HasFlag(relationship);
                source.HasFlag(sheet);
                source.Unused(6);
                source.Text(sheet);
                source.Text(relationship);
                if (named) source.SetText(name, (builtIn ? BuiltInPrefix : string.Empty) + source.ReadText());
                else source.Range("ref");
                return;
            }
            string? title = source.Attribute(name) is string stored ? ExcelSanitizer.DecodeXString(stored) : null;
            bool isBuiltIn = title?.StartsWith(BuiltInPrefix, StringComparison.OrdinalIgnoreCase) == true;
            source.WriteUnsigned(title != null ? 1U : 0U, 1);
            source.WriteUnsigned(isBuiltIn ? 1U : 0U, 1);
            source.HasFlag(relationship);
            source.HasFlag(sheet);
            source.Unused(6);
            source.Text(sheet);
            source.Text(relationship);
            if (title != null) source.WriteText(isBuiltIn ? title.Substring(BuiltInPrefix.Length) : title);
            else source.Range("ref");
        }

        private void FieldContent(OfficeXmlNode field) {
            Names(_formula);
            _tree.Each(field, "sharedItems", 189, 190, SharedItemFields, items => {
                Items(items);
                if (_tree.Reading && items.FirstChild.Exists) items.SetUInt32Attribute("count", (uint)items.Children().Count);
            });
            _tree.Each(field, "fieldGroup", 219, 220, static group => {
                group.Number("par", 4, -1, signed: true);
                group.Number("base", 4, -1, signed: true);
            }, group => {
                _tree.Each(group, "rangePr", 223, 224, GroupRangeFields);
                _tree.Collection(group, "discretePr", "x", 225, 226, Items);
                _tree.Collection(group, "groupItems", null!, 221, 222, Items);
            });
            _tree.Extensions(field, XlsbWriteLoss.Codes.PivotTable, null);
        }

        private void SharedItemFields(XlsbRecordFields items) {
            items.Flag("containsSemiMixedTypes", true);
            items.Flag("containsNonDate", true);
            items.Flag("containsDate", false);
            items.Flag("containsString", true);
            items.Flag("containsBlank", false);
            items.Flag("containsMixedTypes", false);
            items.Flag("containsNumber", false);
            items.Flag("containsInteger", false);
            bool dates = items.ReadBoolean("containsDate") == true;
            string minimum = dates ? "minDate" : "minValue", maximum = dates ? "maxDate" : "maxValue";
            bool limits = items.HasFlag(minimum);
            items.Flag("longText", false);
            items.Unused(6);
            XlsbRecordTree.Count(items, null);
            if (!limits) return;
            Limit(items, minimum, dates);
            Limit(items, maximum, dates);
        }

        private void GroupRangeFields(XlsbRecordFields range) {
            range.Choice("groupBy", 1, GroupUnits, "range");
            range.Flag("autoStart", true);
            range.Flag("autoEnd", true);
            bool dates = range.Reading ? range.ReadBits(1) != 0 : (range.Attribute("groupBy") ?? "range") != "range";
            if (!range.Reading) range.WriteBits(dates ? 1U : 0U, 1);
            range.Unused(5);
            Limit(range, dates ? "startDate" : "startNum", dates);
            Limit(range, dates ? "endDate" : "endNum", dates);
            range.Double("groupInterval", 1D);
        }

        private void Limit(XlsbRecordFields fields, string name, bool date) {
            if (fields.Reading) {
                double value = fields.ReadDouble();
                fields.SetText(name, date ? DateText(ExcelDateSystemConverter.FromSerial(value, _dates)) : InvariantNumberText.Get(value));
            } else if (date) {
                fields.WriteDouble(fields.Attribute(name) is string text ? ExcelDateSystemConverter.ToSerial(ParseDate(text), _dates) : 0D);
            } else {
                fields.WriteDouble(fields.ParseDouble(name) ?? 0D);
            }
        }

        /// <summary>The items of a collection, one record each. Excel may pack runs of them, which reading takes apart.</summary>
        private void Items(OfficeXmlNode owner) {
            if (_tree.Reading) {
                while (_tree.NextType is int type && (IsItem(type) || type == BrtBeginPCDIRun)) {
                    _definitionItems ??= new XlsbCellReadBudget(_tree.Options!.MaxCells);
                    foreach (Item item in ReadItems(_tree.Take(), _tree.Options!)) {
                        _definitionItems.Consume();
                        OfficeXmlNode node = XlsbWorksheetMarkup.Append(owner, item.Name);
                        if (item.Value != null) node.SetAttribute("v", item.Name == "s" ? ExcelSanitizer.EncodeAttributeXString(item.Value) : item.Value);
                        if (item.Unused) node.SetAttribute("u", "1");
                        if (item.Calculated) node.SetAttribute("f", "1");
                    }
                    if (type == BrtBeginPCDIRun && _tree.Take().Type != BrtEndPCDIRun) throw new InvalidDataException("A run of pivot cache items is not closed.");
                }
                return;
            }
            foreach (string name in ItemNames) _tree.Declare(name);
            foreach (OfficeXmlNode node in owner.Children()) {
                bool unused = false, calculated = false;
                foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                    if (attribute.LocalName == "u") unused = XmlConvert.ToBoolean(attribute.Value);
                    else if (attribute.LocalName == "f") calculated = XmlConvert.ToBoolean(attribute.Value);
                    else if (attribute.LocalName != "v" && !XlsbEditorMarkup.IsIgnorable(attribute)) throw Unsupported(node.LocalName, attribute.LocalName);
                }
                if (node.FirstChild.Exists) throw Unsupported(node.LocalName, node.FirstChild.LocalName);
                int index = Array.IndexOf(ItemNames, node.LocalName);
                if (index < 0) return; // The caller reports elements without a record.
                using var payload = new MemoryStream();
                WriteValue(payload, node.LocalName, node.Attribute("v"));
                if (unused || calculated) {
                    XlsbPayloadWriter.WriteUInt16(payload, (ushort)((unused ? 1 : 0) | (calculated ? 2 : 0)));
                    XlsbPayloadWriter.WriteUInt32(payload, 0U);
                }
                _tree.Write((unused || calculated ? BrtPCDIAMissing : BrtPCDIMissing) + index, payload.ToArray());
            }
        }

        private static bool IsItem(int type) => type is >= BrtPCDIMissing and <= BrtPCDIADatetime;

        #endregion

        #region Item values

        private readonly struct Item {
            internal Item(string name, string? value, bool unused, bool calculated = false) {
                Name = name;
                Value = value;
                Unused = unused;
                Calculated = calculated;
            }

            internal string Name { get; }
            internal string? Value { get; }
            /// <summary>Whether the source no longer has the item.</summary>
            internal bool Unused { get; }
            /// <summary>Whether a formula gives its values.</summary>
            internal bool Calculated { get; }
        }

        private static IEnumerable<Item> ReadItems(XlsbRecord record, XlsbImportOptions options) {
            var cursor = new XlsbBinaryCursor(record.Data);
            if (record.Type == BrtBeginPCDIRun) {
                string name = cursor.ReadUInt16() switch { 0x01 => "n", 0x02 => "s", 0x10 => "e", 0x20 => "d", _ => throw Damaged(record) };
                uint count = cursor.ReadUInt32();
                for (uint index = 0; index < count; index++) yield return new Item(name, ReadValue(cursor, name, options), false);
            } else {
                bool annotated = record.Type >= BrtPCDIAMissing;
                string name = ItemNames[record.Type - (annotated ? BrtPCDIAMissing : BrtPCDIMissing)];
                string? value = ReadValue(cursor, name, options);
                int flags = annotated ? cursor.ReadUInt16() : 0;
                // Captions and member properties belong to multidimensional sources.
                if ((flags & 4) != 0 || annotated && cursor.ReadUInt32() != 0U) throw Damaged(record);
                yield return new Item(name, value, (flags & 1) != 0, (flags & 2) != 0);
            }
            if (cursor.Remaining != 0) throw Damaged(record);
        }

        private static string? ReadValue(XlsbBinaryCursor cursor, string name, XlsbImportOptions options) {
            switch (name) {
                case "m": return null;
                case "n": return InvariantNumberText.Get(cursor.ReadDouble());
                case "b": return cursor.ReadByte() != 0 ? "1" : "0";
                case "e":
                    string error = BiffErrorValue.ToText(cursor.ReadByte());
                    return ExcelErrorCode.IsLiteral(error) ? error : throw new InvalidDataException("A pivot cache has an unknown error value.");
                case "s": return cursor.ReadWideString(options, ushort.MaxValue);
                case "x": return InvariantNumberText.Get(cursor.ReadUInt32());
                default:
                    int year = cursor.ReadUInt16(), month = cursor.ReadUInt16(), day = cursor.ReadByte();
                    // Day 0 is the date Excel gives a time without a day.
                    DateTime date = day == 0 ? new DateTime(year, month, 1).AddDays(-1) : new DateTime(year, month, day);
                    return DateText(date.AddHours(cursor.ReadByte()).AddMinutes(cursor.ReadByte()).AddSeconds(cursor.ReadByte()));
            }
        }

        private static void WriteValue(Stream payload, string name, string? value) {
            if (name == "m") return;
            if (value == null) throw Unsupported(name, "v");
            try {
                switch (name) {
                    case "n":
                        if (!OfficeRoundTripText.TryParseFinite(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) throw Unsupported(name, value);
                        XlsbPayloadWriter.WriteDouble(payload, number);
                        break;
                    case "b": payload.WriteByte(XmlConvert.ToBoolean(value) ? (byte)1 : (byte)0); break;
                    case "e":
                        if (!ExcelErrorCode.TryGetCode(value, out byte error)) throw Unsupported(name, value);
                        payload.WriteByte(error);
                        break;
                    case "s":
                        string text = ExcelSanitizer.DecodeXString(value);
                        if (text.Length > ushort.MaxValue) throw Unsupported(name, "v");
                        XlsbPayloadWriter.WriteWideString(payload, text);
                        break;
                    case "x": XlsbPayloadWriter.WriteUInt32(payload, XmlConvert.ToUInt32(value)); break;
                    default: WriteDate(payload, ParseDate(value)); break;
                }
            } catch (Exception exception) when (exception is FormatException or OverflowException) {
                throw Unsupported(name, value);
            }
        }

        private static void WriteDate(Stream payload, DateTime value) {
            // The record counts whole seconds.
            DateTime date = value.AddTicks(TimeSpan.TicksPerSecond / 2);
            bool zero = date.Date == new DateTime(1899, 12, 31);
            if (date.Year < 1900 && !zero) throw Unsupported("d", DateText(value));
            XlsbPayloadWriter.WriteUInt16(payload, (ushort)(zero ? 1900 : date.Year));
            XlsbPayloadWriter.WriteUInt16(payload, (ushort)(zero ? 1 : date.Month));
            payload.WriteByte((byte)(zero ? 0 : date.Day));
            payload.WriteByte((byte)date.Hour);
            payload.WriteByte((byte)date.Minute);
            payload.WriteByte((byte)date.Second);
        }

        private static DateTime ParseDate(string text) {
            try {
                return XmlConvert.ToDateTime(text, XmlDateTimeSerializationMode.RoundtripKind);
            } catch (FormatException) {
                throw Unsupported("d", text);
            }
        }

        private static string DateText(DateTime value) =>
            value.ToString(value.Ticks % TimeSpan.TicksPerSecond == 0 ? DateFormat : DateFormat + ".fff", CultureInfo.InvariantCulture);

        private static NotSupportedException Unsupported(string element, string detail) => new($"Native XLSB generation cannot encode '{detail}' of a pivot cache item '{element}'.");

        private static InvalidDataException Damaged(XlsbRecord record) => new($"The pivot cache record {record.Type} at offset {record.Offset} can't be shown.");

        #endregion

        #region Records

        /// <summary>For each field with values of its own in the records: the item its values have in a compact record, or null when they vary.</summary>
        private static string?[] RecordShape(byte[] definition, bool strict) {
            var shape = new List<string?>();
            foreach (OfficeXmlNode field in XlsbWorksheetMarkup.Parse(definition).Child(Spreadsheet, "cacheFields").Children(Spreadsheet, "cacheField")) {
                if (field.BooleanAttribute("databaseField") == false) continue;
                OfficeXmlNode items = field.Child(Spreadsheet, "sharedItems");
                bool number = items.BooleanAttribute("containsNumber") == true, date = items.BooleanAttribute("containsDate") == true, text = items.BooleanAttribute("containsString") != false;
                if (items.FirstChild.Exists) shape.Add("x");
                else if (strict && items.BooleanAttribute("containsMixedTypes") == true) shape.Add(null);
                else shape.Add(number && !date ? "n" : date && !text ? "d" : "s");
            }
            return shape.ToArray();
        }

        /// <summary>Encodes pivotCacheRecords, given the definition they belong to.</summary>
        internal static byte[] WriteRecords(Stream markup, byte[] definition, long maximumBytes, CancellationToken cancellationToken) {
            string?[] shape = RecordShape(definition, strict: true);
            using var body = new ExcelMemoryLimitStream(maximumBytes);
            using var payload = new MemoryStream();
            var values = new List<(string Name, string? Value)>(shape.Length);
            uint count = 0;
            using (XmlReader reader = XmlReader.Create(markup, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreWhitespace = true })) {
                while (reader.Read()) {
                    if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "r") Flush();
                    if (reader.NodeType != XmlNodeType.Element || reader.Depth == 0) continue;
                    if (reader.Depth == 1 && reader.LocalName == "r") {
                        cancellationToken.ThrowIfCancellationRequested();
                        count++;
                        if (reader.IsEmptyElement) Flush();
                    } else if (reader.Depth == 2 && Array.IndexOf(ItemNames, reader.LocalName) >= 0) {
                        values.Add((reader.LocalName, reader.GetAttribute("v")));
                    } else {
                        throw Unsupported("r", reader.LocalName);
                    }
                }
            }

            using var output = new ExcelMemoryLimitStream(maximumBytes);
            using var header = new MemoryStream();
            XlsbPayloadWriter.WriteUInt32(header, count);
            XlsbRecordWriter.Write(output, BrtBeginPivotCacheRecords, header.ToArray());
            body.Position = 0;
            body.CopyTo(output);
            XlsbRecordWriter.Write(output, BrtEndPivotCacheRecords, Array.Empty<byte>());
            return output.ToArray();

            void Flush() {
                if (values.Count != shape.Length) throw new NotSupportedException($"Native XLSB generation cannot encode a pivot cache record with {values.Count} values for {shape.Length} fields.");
                bool compact = true;
                for (int index = 0; index < shape.Length; index++) compact &= shape[index] == values[index].Name;
                if (!compact) XlsbRecordWriter.Write(body, BrtPCRRecordDt, Array.Empty<byte>());
                payload.SetLength(0);
                foreach ((string name, string? value) in values) {
                    WriteValue(payload, name, value);
                    if (compact) continue;
                    XlsbRecordWriter.Write(body, BrtPCDIMissing + Array.IndexOf(ItemNames, name), payload.ToArray());
                    payload.SetLength(0);
                }
                if (compact) XlsbRecordWriter.Write(body, BrtPCRRecord, payload.ToArray());
                values.Clear();
            }
        }

        /// <summary>Decodes a PivotCache Records part, given the decoded definition it belongs to.</summary>
        internal static byte[] ReadRecords(IReadOnlyList<XlsbRecord> records, byte[] definition, XlsbImportOptions options) {
            string?[] shape = RecordShape(definition, strict: false);
            var tree = new XlsbRecordTree(records, options);
            if (tree.NextType != BrtBeginPivotCacheRecords) throw new InvalidDataException("The pivot cache records have no start.");
            uint count = new XlsbBinaryCursor(tree.Take().Data).ReadUInt32();
            using var output = new MemoryStream();
            using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = new UTF8Encoding(false), CloseOutput = false })) {
                writer.WriteStartDocument(true);
                writer.WriteStartElement("pivotCacheRecords", Main);
                writer.WriteAttributeString("count", InvariantNumberText.Get(count));
                while (tree.NextType is BrtPCRRecord or BrtPCRRecordDt) {
                    XlsbRecord record = tree.Take();
                    writer.WriteStartElement("r", Main);
                    int values = 0;
                    if (record.Type == BrtPCRRecord) {
                        var cursor = new XlsbBinaryCursor(record.Data);
                        foreach (string? name in shape) Write(name!, ReadValue(cursor, name!, options));
                        if (cursor.Remaining != 0) throw Damaged(record);
                    } else {
                        while (tree.NextType is >= BrtPCDIMissing and <= BrtPCDIIndex) {
                            foreach (Item item in ReadItems(tree.Take(), options)) Write(item.Name, item.Value);
                        }
                    }
                    if (values != shape.Length) throw Damaged(record);
                    writer.WriteEndElement();

                    void Write(string name, string? value) {
                        values++;
                        writer.WriteStartElement(name, Main);
                        if (value != null) writer.WriteAttributeString("v", name == "s" ? ExcelSanitizer.EncodeAttributeXString(value) : value);
                        writer.WriteEndElement();
                    }
                }
                writer.WriteEndElement();
            }
            if (tree.Take().Type != BrtEndPivotCacheRecords || tree.NextType != -1) throw new InvalidDataException("The pivot cache records have content that can't be shown.");
            return output.ToArray();
        }

        #endregion
    }
}
