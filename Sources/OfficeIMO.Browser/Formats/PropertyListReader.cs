using System.Xml;

namespace OfficeIMO.Browser;

/// <summary>
/// Reads a binary or XML property list into dictionaries, lists, text, dates and numbers. Values under a skipped key are never
/// decoded, and only their presence is noted.
/// </summary>
internal sealed class PropertyListReader {
    private static readonly DateTimeOffset AppleEpoch = new(2001, 1, 1, 0, 0, 0, TimeSpan.Zero);

    // Safari's file repeats few objects; the bound stops a small file whose objects refer to each other over and over.
    private readonly int _maximumValues;
    private readonly int _maximumDepth;
    private readonly string _skippedKey;
    private readonly CancellationToken _cancellationToken;
    private byte[] _bytes = Array.Empty<byte>();
    private int _values, _offsetSize, _referenceSize, _objects;
    private long _offsetTable, _characters;
    private readonly Dictionary<long, string> _texts = new();

    internal PropertyListReader(string skippedKey, int maximumValues, int maximumDepth, CancellationToken cancellationToken) =>
        (_skippedKey, _maximumValues, _maximumDepth, _cancellationToken) = (skippedKey, maximumValues, maximumDepth, cancellationToken);

    internal bool HasSkippedValues { get; private set; }

    internal object? Read(byte[] bytes) => bytes.Length > 6 && bytes[0] == 'b' && bytes[1] == 'p' ? ReadBinary(bytes) : ReadXml(bytes);

    private void Count(int depth) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (++_values > _maximumValues || depth > _maximumDepth) throw new InvalidDataException("The property list holds more values than its bookmarks can need.");
    }

    private object? ReadBinary(byte[] bytes) {
        if (bytes.Length < 40) throw Damaged();
        _bytes = bytes;
        int trailer = bytes.Length - 32;
        _offsetSize = bytes[trailer + 6];
        _referenceSize = bytes[trailer + 7];
        long objects = Number(trailer + 8, 8), top = Number(trailer + 16, 8);
        _offsetTable = Number(trailer + 24, 8);
        if (_offsetSize is < 1 or > 8 || _referenceSize is < 1 or > 8 || objects < 1 || objects > bytes.Length || top < 0 || top >= objects
            || _offsetTable < 8 || _offsetTable + objects * _offsetSize > trailer) throw Damaged();
        _objects = (int)objects;
        return Value((int)top, 0);
    }

    private long Number(long position, int size) {
        if (position < 0 || position + size > _bytes.Length) throw Damaged();
        long value = 0;
        for (int index = 0; index < size; index++) value = value << 8 | _bytes[position + index];
        return value;
    }

    private object? Value(int reference, int depth) {
        Count(depth);
        long position = Number(_offsetTable + (long)reference * _offsetSize, _offsetSize);
        if (position < 8 || position >= _offsetTable) throw Damaged();
        int marker = _bytes[position++], kind = marker >> 4, size = marker & 15;
        switch (kind) {
            case 0: return marker == 9 ? true : marker == 8 ? false : null;
            case 1 when size <= 3: return Number(position, 1 << size);
            case 1: return null;
            case 2: return size == 3 ? BitConverter.Int64BitsToDouble(Number(position, 8)) : null;
            case 3: return Date(BitConverter.Int64BitsToDouble(Number(position, 8)));
            case 8: return null;
        }
        if (size == 15) {
            int width = _bytes[position];
            if (width >> 4 != 1 || (width & 15) > 3) throw Damaged();
            long count = Number(position + 1, 1 << (width & 15));
            position += 1 + (1 << (width & 15));
            if (count < 0 || count > _bytes.Length) throw Damaged();
            size = (int)count;
        }
        switch (kind) {
            case 4: return null;
            case 5: return Text(position, size, Encoding.ASCII);
            case 6: return Text(position, size * 2L, Encoding.BigEndianUnicode);
            case 10 or 12: {
                var items = new List<object?>();
                for (int index = 0; index < size; index++) items.Add(Value(Reference(position, index), depth + 1));
                return items;
            }
            case 13: {
                var values = new Dictionary<string, object?>(StringComparer.Ordinal);
                for (int index = 0; index < size; index++) {
                    if (Value(Reference(position, index), depth + 1) is not string key) throw Damaged();
                    if (key == _skippedKey) HasSkippedValues = true;
                    else values[key] = Value(Reference(position, size + index), depth + 1);
                }
                return values;
            }
            default: throw Damaged();
        }
    }

    private int Reference(long position, long index) {
        long reference = Number(position + index * _referenceSize, _referenceSize);
        return reference >= 0 && reference < _objects ? (int)reference : throw Damaged();
    }

    private string Text(long position, long length, Encoding encoding) {
        // Many values may share one text. It is decoded once, and the total stays in proportion to the file.
        if (!_texts.TryGetValue(position, out string? text)) {
            if (position + length > _offsetTable) throw Damaged();
            _texts[position] = text = encoding.GetString(_bytes, (int)position, (int)length);
        }
        _characters += text.Length;
        return _characters <= 16L * _bytes.Length + 1_000_000 ? text : throw new InvalidDataException("The property list repeats its text too often.");
    }

    private static object? Date(double seconds) =>
        seconds > -60_000_000_000 && seconds < 250_000_000_000 ? AppleEpoch.AddTicks((long)(seconds * TimeSpan.TicksPerSecond)) : null;

    private object? ReadXml(byte[] bytes) {
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, XmlResolver = null, IgnoreComments = true, IgnoreWhitespace = true, IgnoreProcessingInstructions = true };
        using var reader = XmlReader.Create(new MemoryStream(bytes, writable: false), settings);
        reader.MoveToContent();
        if (reader.LocalName != "plist" || reader.IsEmptyElement) throw Damaged();
        reader.Read();
        return reader.NodeType == XmlNodeType.Element ? XmlValue(reader, 0) : throw Damaged();
    }

    // Leaves the reader on the node after the value.
    private object? XmlValue(XmlReader reader, int depth) {
        Count(depth);
        switch (reader.LocalName) {
            case "dict": {
                var values = new Dictionary<string, object?>(StringComparer.Ordinal);
                foreach (bool _ in Items(reader)) {
                    if (reader.LocalName != "key") throw Damaged();
                    string key = reader.ReadElementContentAsString();
                    if (reader.NodeType != XmlNodeType.Element) throw Damaged();
                    if (key == _skippedKey) {
                        HasSkippedValues = true;
                        reader.Skip();
                    } else values[key] = XmlValue(reader, depth + 1);
                }
                return values;
            }
            case "array": {
                var items = new List<object?>();
                foreach (bool _ in Items(reader)) items.Add(XmlValue(reader, depth + 1));
                return items;
            }
            case "string": return reader.ReadElementContentAsString();
            case "integer": return long.TryParse(reader.ReadElementContentAsString(), NumberStyles.Integer, CultureInfo.InvariantCulture, out long number) ? number : null;
            case "date":
                return DateTimeOffset.TryParse(reader.ReadElementContentAsString(), CultureInfo.InvariantCulture,
                    DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTimeOffset date) ? date : null;
            case "true" or "false": {
                bool value = reader.LocalName == "true";
                reader.Skip();
                return value;
            }
            default:
                reader.Skip();
                return null;
        }
    }

    private static IEnumerable<bool> Items(XmlReader reader) {
        bool empty = reader.IsEmptyElement;
        reader.Read();
        if (empty) yield break;
        while (reader.NodeType != XmlNodeType.EndElement) {
            if (reader.NodeType != XmlNodeType.Element) throw Damaged();
            yield return true;
        }
        reader.Read();
    }

    private static InvalidDataException Damaged() => new("The property list is damaged.");
}
