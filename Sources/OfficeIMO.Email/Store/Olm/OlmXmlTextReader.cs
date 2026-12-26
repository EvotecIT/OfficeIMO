using System.Xml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Decodes the XML of one OLM entry and limits the attributes of a tag to one more than an item may have. The .NET XML reader
/// keeps every attribute of a tag before it returns the element, which takes far more memory than the text of the attributes,
/// so the others are left out before it sees them. The item is refused for the ones it has.
/// </summary>
internal sealed class OlmXmlTextReader : TextReader {
    private enum Markup {
        Text, TagStart, Tag, SingleQuoted, DoubleQuoted, Omitted, OmittedSingleQuoted, OmittedDoubleQuoted,
        Declaration, Comment, CData, Instruction
    }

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
    // Tags seen so far, up to two. The first one is the root.
    private int _tags;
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
            LimitAttributes();
        }
        return true;
    }

    // A byte order mark or the first two characters tell the width of a character. They need four bytes. An XML declaration can
    // name the encoding anywhere before its end.
    private int ReadStart() {
        int count = 0;
        while (count < 4 || IsDeclaration(count) && DeclarationEnd(count) < 0) {
            if (count == _bytes.Length) throw new XmlException("The XML declaration is too long.");
            int read = _stream.Read(_bytes, count, _bytes.Length - count);
            if (read == 0) break;
            count += read;
        }
        return count;
    }

    private bool IsDeclaration(int count) => count >= 4 && _bytes[0] == '<' && _bytes[1] == '?' && _bytes[2] == 'x' && _bytes[3] == 'm';

    private int DeclarationEnd(int count) {
        int end = Array.IndexOf(_bytes, (byte)'>', 0, count);
        return end > 0 && _bytes[end - 1] == '?' ? end - 1 : -1;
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
        int end = IsDeclaration(count) ? DeclarationEnd(count) : -1;
        if (end < 0) return null;
        string text = Encoding.ASCII.GetString(_bytes, 0, end);
        int name = text.IndexOf("encoding", StringComparison.Ordinal);
        if (name < 0) return null;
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

    /// <summary>
    /// Follows the markup of the block and takes attributes over the limit out of it. The tag keeps one more than the limit, so
    /// the item it belongs to is refused later, on its own.
    /// </summary>
    private void LimitAttributes() {
        int written = 0;
        // First character that is kept and not yet moved into place.
        int kept = 0;
        for (int index = 0; index < _count; index++) {
            char value = _characters[index];
            switch (_markup) {
                case Markup.Text:
                    index = Find('<', index);
                    if (index < _count) _markup = Markup.TagStart;
                    break;
                case Markup.TagStart:
                    _attributes = 0;
                    _run = 0;
                    _markup = value switch {
                        '!' => Markup.Declaration, '?' => Markup.Instruction, '>' => Markup.Text, _ => Markup.Tag
                    };
                    if (_markup == Markup.Tag) _tags = Math.Min(_tags + 1, 2);
                    break;
                case Markup.Tag:
                    if (value == '>') _markup = Markup.Text;
                    else if (value == '"') _markup = Markup.DoubleQuoted;
                    else if (value == '\'') _markup = Markup.SingleQuoted;
                    // The root belongs to every item of the entry, and its attributes can declare their namespaces.
                    else if (value == '=' && ++_attributes > _maximumAttributes && _tags == 1)
                        throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem), _attributes, _maximumAttributes);
                    break;
                case Markup.DoubleQuoted:
                case Markup.SingleQuoted:
                    index = Find(_markup == Markup.DoubleQuoted ? '"' : '\'', index);
                    if (index == _count) break;
                    _markup = _attributes > _maximumAttributes ? Markup.Omitted : Markup.Tag;
                    if (_markup == Markup.Omitted) Move(index + 1);
                    break;
                case Markup.Omitted:
                    if (value == '"') _markup = Markup.OmittedDoubleQuoted;
                    else if (value == '\'') _markup = Markup.OmittedSingleQuoted;
                    // The slash of an empty element stays.
                    else if (value == '/') _characters[written++] = value;
                    else if (value == '>') {
                        kept = index;
                        _markup = Markup.Text;
                    }
                    break;
                case Markup.OmittedDoubleQuoted:
                case Markup.OmittedSingleQuoted:
                    index = Find(_markup == Markup.OmittedDoubleQuoted ? '"' : '\'', index);
                    if (index < _count) _markup = Markup.Omitted;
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
        if (_markup is not (Markup.Omitted or Markup.OmittedDoubleQuoted or Markup.OmittedSingleQuoted)) Move(_count);
        _count = written;

        int Find(char value, int start) {
            int found = Array.IndexOf(_characters, value, start, _count - start);
            return found < 0 ? _count : found;
        }

        void Move(int end) {
            if (kept != written) Array.Copy(_characters, kept, _characters, written, end - kept);
            written += end - kept;
        }
    }
}
