using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Styles {
    /// <summary>
    /// Custom slicer and timeline styles with their differential formats: STYLESHEET14, DXF14S, STYLESHEET15 and DXFS15 of the
    /// Styles part grammar (MS-XLSB 2.1.7.50). A style has the name of a table style, which holds its first elements.
    /// </summary>
    internal static class XlsbFilterStyleCodec {
        private const int BrtFRTBegin = 35, BrtFRTEnd = 36;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        // The element types are the TSEType values (MS-XLSB 2.5.150) from FirstType on.
        private sealed record Family(string Namespace, string Prefix, string Name, ushort Version, string FormatsUri, string StylesUri, uint FirstType, string[] Types,
            int BeginFormats, int Format, int BeginSheet, int BeginStyles, int BeginStyle, int BeginElements, int Element) {
            internal string Styles => Name + "Styles";
            internal string DefaultAttribute => "default" + char.ToUpperInvariant(Name[0]) + Name.Substring(1) + "Style";
        }

        private static readonly Family[] Families = {
            new(XlsbFilterControlKind.Excel2010, "x14", "slicer", XlsbPivotTableCodec.Version2010, "{46F421CA-312F-682f-3DD2-61675219B42D}", "{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}", 0x1C, new[] {
                "unselectedItemWithData", "unselectedItemWithNoData", "selectedItemWithData", "selectedItemWithNoData",
                "hoveredUnselectedItemWithData", "hoveredSelectedItemWithData", "hoveredUnselectedItemWithNoData", "hoveredSelectedItemWithNoData"
            }, 1172, 1171, 1131, 1142, 1128, 1144, 1130),
            new(XlsbFilterControlKind.Excel2013, "x15", "timeline", XlsbPivotTableCodec.Version2013, "{A0A4C193-F2C1-4fcb-8827-314CF55A85BB}", "{9260A510-F301-46a8-8635-F512D64BE5F5}", 0x24, new[] {
                "selectionLabel", "timeLevel", "periodLabel1", "periodLabel2", "selectedTimeBlock", "unselectedTimeBlock", "selectedTimeBlockSpace"
            }, 2103, 2102, 2096, 2098, 2093, 2100, 2095)
        };

        /// <summary>Whether a future-record block of the Styles part that starts with this record belongs to the styles.</summary>
        internal static bool IsBlock(int type) => Array.Exists(Families, family => type == family.BeginFormats || type == family.BeginSheet);

        #region Writing

        /// <summary>Whether <paramref name="extension"/> of the style sheet holds slicer or timeline styles, or their formats.</summary>
        internal static bool IsStyles(OfficeXmlNode extension) => !extension.FirstChild.NextSibling.Exists && Array.Exists(Families, family =>
            extension.FirstChild.Is(family.Namespace, family.Styles) || extension.FirstChild.Is(family.Namespace, "dxfs"));

        internal static void Write(Stream output, OfficeXmlNode stylesheet) {
            foreach (Family family in Families) {
                OfficeXmlNode styles = Find(stylesheet, family, family.Styles);
                if (styles.IsNone || styles.FirstChild.IsNone && (styles.Attribute(family.DefaultAttribute) ?? DefaultStyle(family)) == DefaultStyle(family)) continue;
                // The formats have no other use than the custom styles.
                OfficeXmlNode[] formats = styles.FirstChild.Exists && Find(stylesheet, family, "dxfs") is { Exists: true } collection ? collection.Children().ToList().ToArray() : Array.Empty<OfficeXmlNode>();
                if (formats.Length != 0) {
                    Begin(output, family);
                    WriteRecord(output, family.BeginFormats, stream => XlsbPayloadWriter.WriteUInt32(stream, (uint)formats.Length));
                    foreach (OfficeXmlNode format in formats) {
                        if (!format.Is(Spreadsheet, "dxf")) throw Unsupported(format);
                        byte[] payload = XlsbDifferentialFormatCodec.CreateRecord(format).Payload;
                        WriteRecord(output, family.Format, stream => stream.Write(payload, 0, payload.Length));
                    }
                    End(output, family.BeginFormats + 1);
                }
                WriteStyles(output, family, styles, formats.Length, TableStyleNames(stylesheet));
            }
        }

        private static void WriteStyles(Stream output, Family family, OfficeXmlNode styles, int formatCount, HashSet<string> tableStyles) {
            Require(styles, family.DefaultAttribute);
            Begin(output, family);
            XlsbRecordWriter.Write(output, family.BeginSheet, Array.Empty<byte>());
            WriteRecord(output, family.BeginStyles, stream => WriteName(stream, styles.Attribute(family.DefaultAttribute) ?? DefaultStyle(family)));
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode style in styles.Children()) {
                string name = style.Attribute("name") ?? string.Empty;
                OfficeXmlNode elements = style.FirstChild;
                if (!style.Is(family.Namespace, family.Name + "Style") || elements.Exists && (!elements.Is(family.Namespace, family.Name + "StyleElements") || elements.NextSibling.Exists)) throw Unsupported(style);
                if (!tableStyles.Contains(name) || !names.Add(name)) throw new NotSupportedException($"Native XLSB generation cannot encode the {family.Name} style '{name}' without a table style of the same name.");
                Require(style, "name");
                WriteRecord(output, family.BeginStyle, stream => WriteName(stream, name));
                XlsbRecordWriter.Write(output, family.BeginElements, Array.Empty<byte>());
                var types = new HashSet<int>();
                if (elements.Exists) foreach (OfficeXmlNode element in elements.Children()) {
                    int type = Array.IndexOf(family.Types, element.Attribute("type"));
                    uint? format = XlsbWorkbookMarkup.ReadUInt32(element, "dxfId");
                    if (!element.Is(family.Namespace, family.Name + "StyleElement") || element.FirstChild.Exists || type < 0 || !types.Add(type) || format >= formatCount) throw Unsupported(element);
                    Require(element, "type", "dxfId");
                    WriteRecord(output, family.Element, stream => {
                        XlsbPayloadWriter.WriteUInt32(stream, family.FirstType + (uint)type);
                        XlsbPayloadWriter.WriteUInt32(stream, format ?? uint.MaxValue);
                    });
                }
                XlsbRecordWriter.Write(output, family.BeginElements + 1, Array.Empty<byte>());
                XlsbRecordWriter.Write(output, family.BeginStyle + 1, Array.Empty<byte>());
            }
            XlsbRecordWriter.Write(output, family.BeginStyles + 1, Array.Empty<byte>());
            End(output, family.BeginSheet + 1);
        }

        /// <summary>The names of the slicer and timeline styles that can be written.</summary>
        internal static HashSet<string> WritableNames(OfficeXmlNode stylesheet) {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (stylesheet.IsNone) return names;
            try {
                using var output = new MemoryStream();
                Write(output, stylesheet);
            } catch (NotSupportedException) {
                return names;
            }
            foreach (Family family in Families) {
                OfficeXmlNode styles = Find(stylesheet, family, family.Styles);
                if (styles.Exists) foreach (OfficeXmlNode style in styles.Children()) names.Add(style.Attribute("name") ?? string.Empty);
            }
            return names;
        }

        private static HashSet<string> TableStyleNames(OfficeXmlNode stylesheet) => new(ExcelStylesheet.StyleChildren(ExcelStylesheet.StyleCollection(stylesheet, "tableStyles"), "tableStyle")
            .Select(static style => style.Attribute("name") ?? string.Empty), StringComparer.OrdinalIgnoreCase);

        private static OfficeXmlNode Find(OfficeXmlNode stylesheet, Family family, string name) {
            foreach (OfficeXmlNode list in stylesheet.Children(Spreadsheet, "extLst")) {
                foreach (OfficeXmlNode extension in list.Children()) if (extension.FirstChild.Is(family.Namespace, name)) return extension.FirstChild;
            }
            return default;
        }

        private static void Begin(Stream output, Family family) => XlsbRecordWriter.Write(output, BrtFRTBegin, new byte[] { (byte)family.Version, (byte)(family.Version >> 8), 0, 0 });

        private static void End(Stream output, int type) {
            XlsbRecordWriter.Write(output, type, Array.Empty<byte>());
            XlsbRecordWriter.Write(output, BrtFRTEnd, Array.Empty<byte>());
        }

        private static void WriteRecord(Stream output, int type, Action<Stream> write) {
            using var payload = new MemoryStream();
            XlsbPayloadWriter.WriteUInt32(payload, 0U); // FRTBlank
            write(payload);
            XlsbRecordWriter.Write(output, type, payload.ToArray());
        }

        private static void WriteName(Stream output, string name) {
            if (name.Length is 0 or > 255) throw new NotSupportedException("Native XLSB generation cannot encode a slicer or timeline style whose name isn't 1 to 255 characters long.");
            XlsbPayloadWriter.WriteNullableWideString(output, name);
        }

        private static void Require(OfficeXmlNode node, params string[] attributes) {
            if (node.Attributes().Any(attribute => !XlsbEditorMarkup.IsIgnorable(attribute) && (attribute.NamespaceUri.Length != 0 || Array.IndexOf(attributes, attribute.LocalName) < 0))) throw Unsupported(node);
        }

        private static NotSupportedException Unsupported(OfficeXmlNode node) => new($"Native XLSB generation cannot encode the '{node.LocalName}' element of a slicer or timeline style.");

        #endregion

        /// <summary>
        /// Reads the blocks for <see cref="IsBlock"/> into the extensions of a style sheet. Returns None when there is no custom style
        /// and no other default style than Excel's, or a block holds anything else.
        /// </summary>
        internal static OfficeXmlNode Read(IReadOnlyList<List<XlsbRecord>> blocks, Func<XlsbRecord, OfficeXmlNode> decodeFormat, XlsbImportOptions options) {
            OfficeXmlTree tree = OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), Spreadsheet, "extLst");
            var list = new OfficeXmlNode(tree, tree.Root);
            int used = 0;
            foreach (Family family in Families) {
                List<XlsbRecord>? styles = blocks.SingleOrDefault(block => block[1].Type == family.BeginSheet), formats = blocks.SingleOrDefault(block => block[1].Type == family.BeginFormats);
                if (styles == null) continue;
                if (!styles.Exists(record => record.Type == family.BeginStyle)
                    && new Reader(styles, options).Take(family.BeginSheet).Take(family.BeginStyles).ReadName() == DefaultStyle(family)) continue;
                int count = 0;
                if (formats != null) {
                    OfficeXmlNode collection = Extension(list, family, family.FormatsUri, "dxfs");
                    var reader = new Reader(formats, options);
                    count = reader.Take(family.BeginFormats).ReadCount();
                    collection.SetUInt32Attribute("count", (uint)count);
                    for (int index = 0; index < count; index++) collection.Append(decodeFormat(reader.TakeRecord(family.Format)));
                    reader.Take(family.BeginFormats + 1);
                    reader.Complete();
                    used++;
                }
                ReadStyles(Extension(list, family, family.StylesUri, family.Styles), family, new Reader(styles, options), count);
                used++;
            }
            return used == 0 ? default : list;
        }

        private static void ReadStyles(OfficeXmlNode styles, Family family, Reader reader, int formatCount) {
            reader.Take(family.BeginSheet);
            styles.SetAttribute(family.DefaultAttribute, reader.Take(family.BeginStyles).ReadName());
            while (reader.NextType == family.BeginStyle) {
                OfficeXmlNode style = Append(styles, family, family.Name + "Style");
                style.SetAttribute("name", reader.Take(family.BeginStyle).ReadName());
                reader.Take(family.BeginElements);
                OfficeXmlNode elements = Append(style, family, family.Name + "StyleElements");
                while (reader.NextType == family.Element) {
                    reader.Take(family.Element);
                    uint type = reader.ReadUInt32() - family.FirstType, format = reader.ReadUInt32();
                    if (type >= family.Types.Length || format != uint.MaxValue && format >= formatCount) throw new InvalidDataException("A slicer or timeline style has an unknown element.");
                    OfficeXmlNode element = Append(elements, family, family.Name + "StyleElement");
                    element.SetAttribute("type", family.Types[type]);
                    if (format != uint.MaxValue) element.SetUInt32Attribute("dxfId", format);
                }
                reader.Take(family.BeginElements + 1);
                reader.Take(family.BeginStyle + 1);
            }
            reader.Take(family.BeginStyles + 1);
            reader.Take(family.BeginSheet + 1);
            reader.Complete();
        }

        private static string DefaultStyle(Family family) => family.Name == "slicer" ? "SlicerStyleLight1" : "TimeSlicerStyleLight1";

        private static OfficeXmlNode Extension(OfficeXmlNode list, Family family, string uri, string name) {
            OfficeXmlNode extension = XlsbWorksheetMarkup.Append(list, "ext");
            extension.SetAttribute("uri", uri);
            return Append(extension, family, name);
        }

        private static OfficeXmlNode Append(OfficeXmlNode parent, Family family, string name) => parent.Append(parent.CreateElement(family.Namespace, name, family.Prefix));

        /// <summary>Takes the records of a block in order. Every byte of a payload has to be used.</summary>
        private sealed class Reader {
            private readonly List<XlsbRecord> _records;
            private readonly XlsbImportOptions _options;
            private XlsbBinaryCursor? _cursor;
            private int _next = 1; // after BrtFRTBegin

            internal Reader(List<XlsbRecord> records, XlsbImportOptions options) {
                _records = records;
                _options = options;
            }

            internal int NextType => _records[_next].Type;

            internal XlsbRecord TakeRecord(int type) {
                if (_cursor is { Remaining: not 0 } || NextType != type || _next == _records.Count - 1) throw new InvalidDataException("A slicer or timeline style has an unexpected record.");
                _cursor = null;
                return _records[_next++];
            }

            internal Reader Take(int type) {
                byte[] data = TakeRecord(type).Data;
                _cursor = new XlsbBinaryCursor(data);
                if (data.Length != 0) _cursor.ReadUInt32(); // FRTBlank
                return this;
            }

            internal uint ReadUInt32() => _cursor!.ReadUInt32();

            internal int ReadCount() {
                uint count = ReadUInt32();
                return count < _records.Count ? (int)count : throw new InvalidDataException("A slicer or timeline style has too few formats.");
            }

            internal string ReadName() => _cursor!.ReadWideString(_options, 255);

            internal void Complete() {
                if (_cursor is { Remaining: not 0 } || _next != _records.Count - 1) throw new InvalidDataException("A slicer or timeline style has an unexpected record.");
            }
        }
    }
}
