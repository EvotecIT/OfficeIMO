using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Reads the records of one OLM XML entry one after another. Records already read are kept while they are small together, so
/// a calendar or address book can be read in any order; a larger entry is read again when an earlier record is asked for.
/// </summary>
internal sealed class OlmRecordReader : IDisposable {
    /// <summary>Estimated bytes that kept records may take. The record being read is kept whatever it takes.</summary>
    private const long DefaultKeptBytes = 128L * 1024 * 1024;
    private const long BytesPerNode = 96;

    /// <summary>The records the reader projects, by the name of the root element.</summary>
    private static readonly Dictionary<string, KeyValuePair<string, OutlookItemKind>> Collections =
        new Dictionary<string, KeyValuePair<string, OutlookItemKind>>(StringComparer.OrdinalIgnoreCase) {
            ["emails"] = new KeyValuePair<string, OutlookItemKind>("email", OutlookItemKind.Message),
            ["appointments"] = new KeyValuePair<string, OutlookItemKind>("appointment", OutlookItemKind.Appointment),
            ["contacts"] = new KeyValuePair<string, OutlookItemKind>("contact", OutlookItemKind.Contact),
            ["tasks"] = new KeyValuePair<string, OutlookItemKind>("task", OutlookItemKind.Task),
            ["notes"] = new KeyValuePair<string, OutlookItemKind>("note", OutlookItemKind.Note)
        };

    private readonly Func<Stream> _open;
    private readonly EmailStoreReaderOptions _options;
    private readonly long _maximumKeptBytes;
    private readonly Dictionary<int, Record> _kept = new Dictionary<int, Record>();
    private OfficeXmlLimitingReader? _reader;
    private OlmXmlTextReader? _text;
    // Kept records stay below their root, whose namespace prefixes they can use.
    private XElement? _root;
    private string? _itemName;
    private long _keptBytes;
    private int _first;
    private int _next;
    private bool _ended;

    /// <param name="open">Opens the decoded entry. It is called again when an earlier record has to be read again.</param>
    /// <param name="options">Reader limits.</param>
    /// <param name="maximumKeptBytes">Estimated bytes that kept records may take.</param>
    internal OlmRecordReader(Func<Stream> open, EmailStoreReaderOptions options, long maximumKeptBytes = DefaultKeptBytes) {
        _maximumKeptBytes = maximumKeptBytes;
        _open = open;
        _options = options;
    }

    /// <summary>Token of the current call. The entry can stay open between calls.</summary>
    internal CancellationToken CancellationToken { get; set; }

    /// <summary>What the records are, or null when the entry is not a collection the reader projects.</summary>
    internal OutlookItemKind? Kind { get; private set; }

    /// <summary>Times the entry was opened.</summary>
    internal int Openings { get; private set; }

    /// <summary>Whether an element below the root is a record.</summary>
    internal static bool IsRecord(string rootName, string name) =>
        Collections.TryGetValue(rootName, out KeyValuePair<string, OutlookItemKind> collection) &&
        string.Equals(collection.Key, name, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Nodes of one record that are read before it is refused. Elements and attributes are counted exactly once the record is
    /// there. This stops one that has far too many earlier; an ordinary record has white space and a text for each element at most.
    /// </summary>
    internal static long MaximumNodes(EmailStoreReaderOptions options) => 4L * options.MaxPropertiesPerItem + 1024;

    /// <summary>Reads the rest of the entry, which also shows that it is well formed, and returns the number of records.</summary>
    internal int ReadToEnd() {
        while (!_ended) ReadNext();
        return _next;
    }

    /// <summary>Returns a record, or null when the entry has fewer.</summary>
    /// <exception cref="OfficeLimitExceededException">The record has more nodes than an item may have. Others can still be read.</exception>
    internal XElement? Read(int index) {
        if (index < _first) Restart();
        while (index >= _next && !_ended) ReadNext();
        if (index >= _next) return null;
        Record record = _kept[index];
        return record.Element ?? throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem),
            record.Nodes, _options.MaxPropertiesPerItem);
    }

    public void Dispose() {
        _reader?.Dispose();
        _reader = null;
        _ended = true;
    }

    private void Restart() {
        Dispose();
        _kept.Clear();
        _root = null;
        _keptBytes = 0;
        _first = _next = 0;
        _ended = false;
    }

    private void Open() {
        Openings++;
        Stream stream = _open();
        try {
            _reader = OlmXmlTextReader.Open(stream, "OLM XML", _options, () => CancellationToken, out _text);
        } catch {
            stream.Dispose();
            throw;
        }
        while (_reader.Read() && _reader.NodeType != XmlNodeType.Element) { }
        _root = new XElement(XName.Get(_reader.LocalName, _reader.NamespaceURI));
        bool known = Collections.TryGetValue(_reader.LocalName, out KeyValuePair<string, OutlookItemKind> collection);
        _itemName = known ? collection.Key : null;
        Kind = known ? collection.Value : null;
        bool isEmpty = _reader.IsEmptyElement;
        while (_reader.MoveToNextAttribute()) {
            _root.Add(new XAttribute(XName.Get(_reader.LocalName, _reader.Prefix.Length == 0 ? string.Empty : _reader.NamespaceURI), _reader.Value));
        }
        _reader.MoveToElement();
        if (isEmpty) ReadTrailer();
        else _reader.Read();
    }

    private void ReadNext() {
        if (_reader == null) {
            Open();
            return;
        }
        if (_reader.NodeType == XmlNodeType.EndElement) {
            ReadTrailer();
        } else if (_reader.NodeType != XmlNodeType.Element) {
            _reader.Read();
        } else if (_itemName == null || !string.Equals(_reader.LocalName, _itemName, StringComparison.OrdinalIgnoreCase)) {
            _reader.Skip();
        } else {
            Keep(ReadRecord(_reader));
        }
    }

    // Damage after the last record makes the entry unreadable, as it does before it.
    private void ReadTrailer() {
        while (_reader!.Read()) { }
        Dispose();
    }

    private Record ReadRecord(OfficeXmlLimitingReader reader) {
        long start = _text!.CharactersRead;
        int depth = reader.Depth;
        int ownAttributes = reader.AttributeCount;
        reader.BeginRecord(MaximumNodes(_options));
        XElement? element;
        try {
            element = (XElement)XNode.ReadFrom(reader);
        } catch (OfficeLimitExceededException) when (reader.IsRecordTooLarge) {
            element = null;
        }
        long nodes = reader.RecordNodes + ownAttributes;
        reader.BeginRecord(long.MaxValue);
        if (element != null) return new Record(element, nodes, nodes * BytesPerNode + 2 * (_text.CharactersRead - start));
        // The limit can also be reached at the node after the record, which then is the next one to read.
        bool isInside = reader.Depth > depth;
        while (reader.Depth > depth) reader.Read();
        if (isInside) reader.Read();
        return new Record(null, nodes, 0);
    }

    private void Keep(Record record) {
        _kept.Add(_next++, record);
        _keptBytes += record.Bytes;
        if (record.Element != null) _root!.Add(record.Element);
        while (_keptBytes > _maximumKeptBytes && _first < _next - 1) {
            Record oldest = _kept[_first];
            _kept.Remove(_first++);
            _keptBytes -= oldest.Bytes;
            oldest.Element?.Remove();
        }
    }

    private readonly struct Record {
        internal Record(XElement? element, long nodes, long bytes) {
            Element = element;
            Nodes = nodes;
            Bytes = bytes;
        }

        /// <summary>The record, or null when it has more nodes than an item may have.</summary>
        internal XElement? Element { get; }
        internal long Nodes { get; }
        internal long Bytes { get; }
    }
}
