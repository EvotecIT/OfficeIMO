using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Xlsb.Write;

namespace OfficeIMO.Excel.Xlsb.Biff12 {
    /// <summary>
    /// Nested record collections and the elements that hold the same content. Like <see cref="XlsbRecordFields"/>, a structure
    /// is stated once and runs in both directions.
    /// </summary>
    internal sealed class XlsbRecordTree {
        private const int BrtFRTBegin = 35, BrtFRTEnd = 36, BrtACBegin = 37, BrtACEnd = 38;
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
        private readonly IReadOnlyList<XlsbRecord>? _input;
        private int _position;
        // Names of the children written for each open element, to notice those that nothing writes.
        private readonly Stack<HashSet<string>> _written = new Stack<HashSet<string>>();

        internal XlsbRecordTree() { }

        internal XlsbRecordTree(IReadOnlyList<XlsbRecord> input, XlsbImportOptions options) {
            _input = input;
            Options = options;
        }

        internal bool Reading => _input != null;

        /// <summary>The limits to read with, or null when writing.</summary>
        internal XlsbImportOptions? Options { get; }

        /// <summary>The records written so far.</summary>
        internal List<XlsbGeneratedRecord> Output { get; } = new List<XlsbGeneratedRecord>();

        /// <summary>How many blocks of newer Excel versions had no place in the elements.</summary>
        internal int SkippedExtensions { get; private set; }

        /// <summary>The type of the next record, or -1 after the last one.</summary>
        internal int NextType {
            get {
                SkipAlternateContent();
                return _position < _input!.Count ? _input[_position].Type : -1;
            }
        }

        internal XlsbRecord Take() {
            SkipAlternateContent();
            if (_position >= _input!.Count) throw new InvalidDataException("A record collection is not closed.");
            Options!.CancellationToken.ThrowIfCancellationRequested();
            return _input[_position++];
        }

        // Revision ids and other content that only applications which understand it read.
        private void SkipAlternateContent() {
            while (_position < _input!.Count && _input[_position].Type == BrtACBegin) {
                while (_position < _input.Count && _input[_position].Type != BrtACEnd) _position++;
                _position++;
            }
        }

        /// <summary>Reads or writes the outermost element.</summary>
        internal void Root(OfficeXmlNode element, int begin, int end, Action<XlsbRecordFields> fields, Action<OfficeXmlNode> children) {
            if (Reading && NextType != begin) throw new InvalidDataException($"The part does not start with record {begin}.");
            One(element, begin, end, fields, children);
            if (Reading && NextType != -1) throw new InvalidDataException("The part has records after its end.");
        }

        /// <summary>Reads or writes every child <paramref name="name"/>, each a pair of records around its own content.</summary>
        /// <param name="parent">The element with the children.</param>
        /// <param name="name">The name of the child element.</param>
        /// <param name="begin">The record that starts a child.</param>
        /// <param name="end">The record that ends it, or 0 when a child is one record.</param>
        /// <param name="fields">The layout of the first record.</param>
        /// <param name="children">What stands between the two records.</param>
        internal void Each(OfficeXmlNode parent, string name, int begin, int end, Action<XlsbRecordFields> fields, Action<OfficeXmlNode>? children = null) {
            if (Reading) {
                while (NextType == begin) One(XlsbWorksheetMarkup.Append(parent, name), begin, end, fields, children);
                return;
            }
            Declare(name);
            foreach (OfficeXmlNode child in parent.Children(Spreadsheet, name)) One(child, begin, end, fields, children);
        }

        /// <summary>A collection whose record states how many children it has.</summary>
        internal void Collection(OfficeXmlNode parent, string name, string item, int begin, int end, Action<OfficeXmlNode> children) =>
            Each(parent, name, begin, end, fields => Count(fields, item), node => {
                children(node);
                if (Reading) node.SetUInt32Attribute("count", (uint)node.Children().Count);
            });

        /// <summary>The number of children named <paramref name="item"/>, or of all children for null. Reading trusts the records instead.</summary>
        internal static uint Count(XlsbRecordFields fields, string? item) {
            fields.Ignore("count");
            if (fields.Reading) return fields.ReadUnsigned(4);
            uint count = (uint)(item == null ? fields.Element.Children().Count : fields.Element.Children(Spreadsheet, item).Count);
            fields.WriteUnsigned(count, 4);
            return count;
        }

        /// <summary>Marks a child that <see cref="Each"/> does not write.</summary>
        internal void Declare(string name) {
            if (!Reading && _written.Count != 0) _written.Peek().Add(name);
        }

        private void One(OfficeXmlNode element, int begin, int end, Action<XlsbRecordFields> describe, Action<OfficeXmlNode>? children) {
            XlsbRecordFields fields = Reading ? new XlsbRecordFields(element, Take().Data, Options!) : new XlsbRecordFields(element);
            describe(fields);
            byte[] payload = fields.Complete();
            if (!Reading) Write(begin, payload);
            _written.Push(new HashSet<string>(StringComparer.Ordinal));
            children?.Invoke(element);
            HashSet<string> written = _written.Pop();
            if (Reading) {
                if (end != 0 && Take() is { } last && last.Type != end) throw new InvalidDataException($"Record {last.Type} stands in a {element.LocalName} collection that can't hold it.");
                return;
            }
            foreach (OfficeXmlNode child in element.Children()) {
                if (child.NamespaceId != Spreadsheet || !written.Contains(child.LocalName)) {
                    throw new NotSupportedException($"Native XLSB generation does not support '{child.LocalName}' in a {element.LocalName} element.");
                }
            }
            if (end != 0) Write(end, Array.Empty<byte>());
        }

        /// <summary>The written records as a part.</summary>
        internal byte[] ToArray(long maximumBytes = int.MaxValue) {
            using var output = new ExcelMemoryLimitStream(maximumBytes);
            foreach (XlsbGeneratedRecord record in Output) XlsbRecordWriter.Write(output, record.Type, record.Payload);
            return output.ToArray();
        }

        internal void Write(int type, byte[] payload) => Output.Add(new XlsbGeneratedRecord(type, payload));

        /// <summary>Settings of newer Excel versions: an element inside <c>extLst</c>, or a record between future-record boundaries.</summary>
        internal sealed class Extension {
            internal Extension(string uri, string namespaceUri, string prefix, string name, uint version, int begin, int end, Action<XlsbRecordFields> fields, bool hasHeader = true) {
                HasHeader = hasHeader;
                Uri = uri;
                NamespaceUri = namespaceUri;
                Prefix = prefix;
                Name = name;
                Version = new byte[] { (byte)version, (byte)(version >> 8), (byte)(version >> 16), (byte)(version >> 24) };
                Begin = begin;
                End = end;
                Fields = fields;
            }

            /// <summary>Child elements with nothing but text, each with the record that holds it.</summary>
            internal (string Name, int Record)[] Texts { get; init; } = Array.Empty<(string, int)>();

            internal string Uri { get; }
            internal string NamespaceUri { get; }
            internal string Prefix { get; }
            internal string Name { get; }
            internal byte[] Version { get; }
            internal int Begin { get; }
            internal int End { get; }
            internal Action<XlsbRecordFields> Fields { get; }

            /// <summary>Whether the record repeats the future-record header, which almost every one does.</summary>
            internal bool HasHeader { get; }
        }

        /// <summary>Reads or writes the extensions of an element. One without a record is a loss of its own, not of the whole part.</summary>
        internal void Extensions(OfficeXmlNode parent, string lossCode, ExcelSheet? sheet, params Extension[] known) =>
            Extensions(parent, lossCode, sheet, known, OfficeXmlNamespaces.KnownUri(OfficeXmlNamespaces.SpreadsheetML)!);

        /// <summary>Reads or writes the extensions in a list element of the namespace <paramref name="listNamespace"/>.</summary>
        internal void Extensions(OfficeXmlNode parent, string lossCode, ExcelSheet? sheet, Extension[] known, string listNamespace) {
            if (Reading) {
                OfficeXmlNode list = default;
                while (NextType == BrtFRTBegin) {
                    Take();
                    XlsbRecord record = Take();
                    Extension? extension = Array.Find(known, item => item.Begin == record.Type);
                    if (extension == null) {
                        SkippedExtensions++;
                        int depth = record.Type == BrtFRTBegin ? 2 : record.Type == BrtFRTEnd ? 0 : 1;
                        while (depth != 0) depth += Take().Type switch { BrtFRTBegin => 1, BrtFRTEnd => -1, _ => 0 };
                        continue;
                    }
                    if (list.IsNone) list = parent.Append(parent.CreateElement(listNamespace, "extLst", string.Empty));
                    OfficeXmlNode holder = XlsbWorksheetMarkup.Append(list, "ext");
                    holder.SetAttribute("uri", extension.Uri);
                    OfficeXmlNode content = holder.Append(holder.CreateElement(extension.NamespaceUri, extension.Name, extension.Prefix));
                    var fields = new XlsbRecordFields(content, record.Data, Options!);
                    if (extension.HasHeader) fields.ReadUnsigned(4); // FRTBlank
                    extension.Fields(fields);
                    fields.Complete();
                    while (Array.Find(extension.Texts, item => item.Record == NextType) is { Name: { } name }) {
                        var cursor = new XlsbBinaryCursor(Take().Data);
                        cursor.ReadUInt32(); // FRTBlank
                        content.Append(content.CreateElement(extension.NamespaceUri, name, extension.Prefix)).SetInnerText(cursor.ReadWideString(Options!));
                        if (cursor.Remaining != 0) throw new InvalidDataException($"The {extension.Name} extension has unexpected bytes.");
                    }
                    if (extension.End != 0 && Take().Type != extension.End || Take().Type != BrtFRTEnd) throw new InvalidDataException($"The {extension.Name} extension is not closed.");
                }
                return;
            }
            Declare("extLst");
            foreach (OfficeXmlNode list in parent.Children().ToList().Where(child => child.Is(listNamespace, "extLst"))) {
                foreach (OfficeXmlNode holder in list.Children()) {
                    OfficeXmlNode content = holder.FirstChild;
                    Extension? extension = Array.Find(known, item => content.Exists && content.LocalName == item.Name && content.NamespaceUri == item.NamespaceUri);
                    // Says only that a timeline uses the cache, which the timeline itself says too. It has no record.
                    if (content.LocalName == "timelinePivotCacheDefinition" && content.NextSibling.IsNone) continue;
                    XlsbWriteLoss.TryWrite(lossCode, sheet, () => {
                        if (extension == null || content.NextSibling.Exists || !content.Children().ToList().All(child => child.NamespaceUri == extension.NamespaceUri
                            && child.FirstChild.IsNone && !child.HasAttributes && Array.Exists(extension.Texts, item => item.Name == child.LocalName))) {
                            throw new NotSupportedException($"Native XLSB generation cannot encode the extension '{(content.Exists ? content.LocalName : holder.Attribute("uri"))}' of a {parent.LocalName} element.");
                        }
                        var fields = new XlsbRecordFields(content);
                        if (extension.HasHeader) fields.WriteUnsigned(0U, 4); // FRTBlank
                        extension.Fields(fields);
                        byte[] payload = fields.Complete();
                        Write(BrtFRTBegin, extension.Version);
                        Write(extension.Begin, payload);
                        foreach (OfficeXmlNode child in content.Children()) {
                            using var text = new MemoryStream();
                            XlsbPayloadWriter.WriteUInt32(text, 0U); // FRTBlank
                            XlsbPayloadWriter.WriteWideString(text, child.InnerText);
                            Write(Array.Find(extension.Texts, item => item.Name == child.LocalName).Record, text.ToArray());
                        }
                        if (extension.End != 0) Write(extension.End, Array.Empty<byte>());
                        Write(BrtFRTEnd, Array.Empty<byte>());
                    });
                }
            }
        }
    }
}
