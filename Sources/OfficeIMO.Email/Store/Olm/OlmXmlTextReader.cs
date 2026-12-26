using System.Xml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Decodes the XML of one OLM entry and refuses a tag with more attributes than an item may have. The .NET XML reader keeps
/// every attribute of a tag before it returns the element, which takes far more memory than the text of the attributes, so
/// they are counted before it sees them.
/// </summary>
internal sealed class OlmXmlTextReader : TextReader {
    private enum Markup { Text, TagStart, Tag, SingleQuoted, DoubleQuoted, Declaration, Comment, CData, Instruction }

    // Not a character of XML, so the XML reader stops exactly where the bytes are damaged and keeps what comes before.
    private static readonly DecoderFallback InvalidBytes = new DecoderReplacementFallback("\uFFFF");

    private readonly Stream _stream;
    private readonly int _maximumAttributes;
    private readonly Func<CancellationToken> _cancellation;
    private readonly byte[] _bytes = new byte[8192];
    private char[] _characters = Array.Empty<char>();
    private Decoder? _decoder;
    private int _position;
    private int _count;
    private bool _ended;
    private Markup _markup;
    private int _attributes;
    // Dashes, closing brackets or question marks in a row, which can be the start of the end of a construct.
    private int _run;

    private OlmXmlTextReader(Stream stream, int maximumAttributes, Func<CancellationToken> cancellation) {
        _stream = stream;
        _maximumAttributes = maximumAttributes;
        _cancellation = cancellation;
    }

    /// <summary>Characters handed to the XML reader so far.</summary>
    internal long CharactersRead { get; private set; }

    /// <summary>Opens the XML of an entry with the limits of a normal read. Disposing the reader closes the stream.</summary>
    internal static OfficeXmlLimitingReader Open(Stream stream, string formatName, EmailStoreReaderOptions options,
        Func<CancellationToken> cancellation, out OlmXmlTextReader text) {
        text = new OlmXmlTextReader(stream, options.MaxPropertiesPerItem, cancellation);
        long nodes = (long)options.MaxPropertiesPerItem * options.MaxItems;
        return new OfficeXmlLimitingReader(XmlReader.Create(text, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = options.MaxXmlCharactersPerItem,
            MaxCharactersFromEntities = 0,
            IgnoreComments = true,
            CloseInput = true
        }), formatName, options.MaxBTreeDepth, (int)Math.Min(int.MaxValue, nodes + 1), (int)Math.Min(int.MaxValue, nodes),
            CancellationToken.None);
    }

    public override int Peek() => Fill() ? _characters[_position] : -1;

    public override int Read() {
        if (!Fill()) return -1;
        CharactersRead++;
        return _characters[_position++];
    }

    public override int Read(char[] buffer, int index, int count) {
        ArgumentNullException.ThrowIfNull(buffer);
        if (index < 0 || count < 0 || index > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        // One block at a time, so a failure of the source does not take the characters before it with it.
        if (count == 0 || !Fill()) return 0;
        int copied = Math.Min(count, _count - _position);
        Array.Copy(_characters, _position, buffer, index, copied);
        _position += copied;
        CharactersRead += copied;
        return copied;
    }

    protected override void Dispose(bool disposing) {
        if (disposing) _stream.Dispose();
        base.Dispose(disposing);
    }

    private bool Fill() {
        while (_position == _count) {
            if (_ended) return false;
            _cancellation().ThrowIfCancellationRequested();
            int start = 0;
            int read;
            if (_decoder == null) {
                read = ReadStart();
                start = SelectEncoding(read);
            } else read = _stream.Read(_bytes, 0, _bytes.Length);
            _ended = read == 0;
            _position = 0;
            _count = _decoder!.GetChars(_bytes, start, read - start, _characters, 0, flush: _ended);
            CountAttributes();
        }
        return true;
    }

    // A byte order mark or the first two characters tell the width of a character. They need four bytes.
    private int ReadStart() {
        int count = 0;
        while (count < 4) {
            int read = _stream.Read(_bytes, count, _bytes.Length - count);
            if (read == 0) break;
            count += read;
        }
        return count;
    }

    private int SelectEncoding(int count) {
        int skipped = 0;
        Encoding encoding;
        if (StartsWith(0xEF, 0xBB, 0xBF)) { encoding = Get("utf-8"); skipped = 3; }
        else if (StartsWith(0xFF, 0xFE, 0, 0)) { encoding = Get("utf-32"); skipped = 4; }
        else if (StartsWith(0, 0, 0xFE, 0xFF)) { encoding = Get("utf-32BE"); skipped = 4; }
        else if (StartsWith(0xFF, 0xFE)) { encoding = Get("utf-16"); skipped = 2; }
        else if (StartsWith(0xFE, 0xFF)) { encoding = Get("utf-16BE"); skipped = 2; }
        else if (StartsWith((byte)'<', 0, 0, 0)) encoding = Get("utf-32");
        else if (StartsWith(0, 0, 0, (byte)'<')) encoding = Get("utf-32BE");
        else if (StartsWith((byte)'<', 0)) encoding = Get("utf-16");
        else if (StartsWith(0, (byte)'<')) encoding = Get("utf-16BE");
        else encoding = Get(ReadDeclaredEncoding(count) ?? "utf-8");
        _decoder = encoding.GetDecoder();
        _characters = new char[encoding.GetMaxCharCount(_bytes.Length)];
        return skipped;

        bool StartsWith(params byte[] prefix) {
            if (count < prefix.Length) return false;
            for (int index = 0; index < prefix.Length; index++) if (_bytes[index] != prefix[index]) return false;
            return true;
        }
    }

    private string? ReadDeclaredEncoding(int count) {
        string text = Encoding.ASCII.GetString(_bytes, 0, Math.Min(count, 512));
        if (!text.StartsWith("<?xml", StringComparison.Ordinal)) return null;
        int end = text.IndexOf("?>", StringComparison.Ordinal);
        int name = text.IndexOf("encoding", StringComparison.Ordinal);
        if (name < 0 || end >= 0 && name > end) return null;
        int open = text.IndexOfAny(new[] { '"', '\'' }, name);
        int close = open < 0 ? -1 : text.IndexOf(text[open], open + 1);
        return close < 0 ? null : text.Substring(open + 1, close - open - 1);
    }

    private static Encoding Get(string name) {
        try {
            return OfficeCodePages.GetEncoding(name, EncoderFallback.ExceptionFallback, InvalidBytes);
        } catch (Exception exception) when (exception is ArgumentException or NotSupportedException) {
            throw new XmlException("The XML declares an encoding that is not supported.", exception);
        }
    }

    private void CountAttributes() {
        for (int index = 0; index < _count; index++) {
            char value = _characters[index];
            switch (_markup) {
                case Markup.Text:
                    index = Array.IndexOf(_characters, '<', index, _count - index);
                    if (index < 0) return;
                    _markup = Markup.TagStart;
                    break;
                case Markup.TagStart:
                    _attributes = 0;
                    _run = 0;
                    _markup = value switch {
                        '!' => Markup.Declaration, '?' => Markup.Instruction, '>' => Markup.Text, _ => Markup.Tag
                    };
                    break;
                case Markup.Tag:
                    if (value == '>') _markup = Markup.Text;
                    else if (value == '"') _markup = Markup.DoubleQuoted;
                    else if (value == '\'') _markup = Markup.SingleQuoted;
                    else if (value == '=' && ++_attributes > _maximumAttributes)
                        throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem), _attributes, _maximumAttributes);
                    break;
                case Markup.DoubleQuoted:
                case Markup.SingleQuoted:
                    index = Array.IndexOf(_characters, _markup == Markup.DoubleQuoted ? '"' : '\'', index, _count - index);
                    if (index < 0) return;
                    _markup = Markup.Tag;
                    break;
                case Markup.Declaration:
                    _markup = value == '-' ? Markup.Comment : value == '[' ? Markup.CData : Markup.Tag;
                    // The second dash of "<!--" does not belong to the end of the comment.
                    if (value == '-') _run = -1;
                    break;
                case Markup.Comment:
                    if (value == '>' && _run >= 2) _markup = Markup.Text;
                    else _run = value == '-' ? _run + 1 : 0;
                    break;
                case Markup.CData:
                    if (value == '>' && _run >= 2) _markup = Markup.Text;
                    else _run = value == ']' ? _run + 1 : 0;
                    break;
                case Markup.Instruction:
                    if (value == '>' && _run >= 1) _markup = Markup.Text;
                    else _run = value == '?' ? _run + 1 : 0;
                    break;
            }
        }
    }
}
