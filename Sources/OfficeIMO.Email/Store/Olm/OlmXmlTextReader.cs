using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Decodes the XML of one OLM entry and replaces an element that has more attributes than an item may have. The .NET XML reader
/// keeps every attribute of a tag before it returns the element, which takes far more memory than the text of the attributes.
/// The small element that it sees instead has too many attributes too, so the item is refused and keeps its position.
/// </summary>
internal sealed class OlmXmlTextReader : TextReader {
    private enum Markup {
        Text, TagStart, Tag, SingleQuoted, DoubleQuoted, Declaration, Comment, CData, Instruction
    }

    // Not a character of XML, so the XML reader stops exactly where the bytes are damaged and keeps what comes before.
    private static readonly DecoderFallback InvalidBytes = new DecoderReplacementFallback("\uFFFF");

    private readonly Stream _stream;
    private readonly int _maximumAttributes;
    private readonly long _maximumCharacters;
    private readonly Func<CancellationToken> _cancellation;
    private readonly byte[] _bytes = new byte[8192];
    private char[] _characters = Array.Empty<char>();
    // What the XML reader gets, up to _count. A tag that is not complete yet follows it.
    private char[] _output = Array.Empty<char>();
    private int _outputCount;
    private int _tagStart = -1;
    private Decoder? _decoder;
    private int _position;
    private int _count;
    private bool _ended;
    private Markup _markup;
    private int _attributes;
    private bool _rootSeen;
    private bool _isEndTag;
    // Whether the last character of the tag outside quotes is a slash, which makes an element empty.
    private bool _slash;
    private bool _omitting;
    private int _omittedDepth;
    // Dashes, closing brackets or question marks in a row, which can be the start of the end of a construct.
    private int _run;

    private OlmXmlTextReader(Stream stream, EmailStoreReaderOptions options, Func<CancellationToken> cancellation) {
        _stream = stream;
        _maximumAttributes = options.MaxPropertiesPerItem;
        _maximumCharacters = options.MaxXmlCharactersPerItem;
        _cancellation = cancellation;
    }

    /// <summary>Characters handed to the XML reader so far.</summary>
    internal long CharactersRead { get; private set; }

    /// <summary>Opens the XML of an entry with the limits of a normal read. Disposing the reader closes the stream.</summary>
    internal static OfficeXmlLimitingReader Open(Stream stream, string formatName, EmailStoreReaderOptions options,
        Func<CancellationToken> cancellation, out OlmXmlTextReader text) {
        text = new OlmXmlTextReader(stream, options, cancellation);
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

    public override int Peek() => Fill() ? _output[_position] : -1;

    public override int Read() {
        if (!Fill()) return -1;
        CharactersRead++;
        return _output[_position++];
    }

    public override int Read(char[] buffer, int index, int count) {
        ArgumentNullException.ThrowIfNull(buffer);
        if (index < 0 || count < 0 || index > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        // One block at a time, so a failure of the source does not take the characters before it with it.
        if (count == 0 || !Fill()) return 0;
        int copied = Math.Min(count, _count - _position);
        Array.Copy(_output, _position, buffer, index, copied);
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
            int characters = _decoder!.GetChars(_bytes, start, read - start, _characters, 0, flush: _ended);
            if (_count > 0) {
                _outputCount -= _count;
                Array.Copy(_output, _count, _output, 0, _outputCount);
                if (_tagStart >= 0) _tagStart -= _count;
                _position = _count = 0;
            }
            LimitAttributes(characters);
            _count = _tagStart < 0 || _ended ? _outputCount : _tagStart;
            // The XML reader counts characters when it gets them, and it does not get this tag before its end.
            if (_outputCount - _count > _maximumCharacters)
                throw new XmlException("The XML has a tag that is longer than " + nameof(EmailStoreReaderOptions.MaxXmlCharactersPerItem) + " allows.");
        }
        return true;
    }

    // A byte order mark or the first two characters tell the width of a character, and six bytes whether there is an XML
    // declaration. It can name the encoding anywhere before its end.
    private int ReadStart() {
        int count = 0;
        while (count < 6 || IsDeclaration(count) && DeclarationEnd(count) < 0) {
            if (count == _bytes.Length) throw new XmlException("The XML declaration is too long.");
            int read = _stream.Read(_bytes, count, _bytes.Length - count);
            if (read == 0) break;
            count += read;
        }
        return count;
    }

    private bool IsDeclaration(int count) => count >= 6 && _bytes[0] == '<' && _bytes[1] == '?' && _bytes[2] == 'x' &&
        _bytes[3] == 'm' && _bytes[4] == 'l' && _bytes[5] is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n';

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
    /// Follows the markup of a block and copies it to the output. A tag stays back until its end, because with too many
    /// attributes it is replaced, together with everything up to its end tag.
    /// </summary>
    private void LimitAttributes(int count) {
        // First character that is not copied yet.
        int start = 0;
        for (int index = 0; index < count; index++) {
            char value = _characters[index];
            switch (_markup) {
                case Markup.Text:
                    index = Find('<', index);
                    if (index == count) break;
                    _markup = Markup.TagStart;
                    if (_omitting) break;
                    Copy(index);
                    _tagStart = _outputCount;
                    break;
                case Markup.TagStart:
                    _run = 0;
                    _slash = false;
                    _markup = value switch {
                        '!' => Markup.Declaration, '?' => Markup.Instruction, '>' => Markup.Text, _ => Markup.Tag
                    };
                    if (_markup != Markup.Tag) {
                        _tagStart = -1;
                        break;
                    }
                    _attributes = 0;
                    _isEndTag = value == '/';
                    break;
                case Markup.Tag:
                    if (value == '"') _markup = Markup.DoubleQuoted;
                    else if (value == '\'') _markup = Markup.SingleQuoted;
                    else if (value == '>') {
                        _markup = Markup.Text;
                        _rootSeen = true;
                        _tagStart = -1;
                        if (_omitting) {
                            if (_isEndTag) _omittedDepth--;
                            else if (!_slash) _omittedDepth++;
                            if (_omittedDepth > 0) break;
                            _omitting = false;
                            start = index + 1;
                        }
                    } else if (value == '=' && !_omitting && ++_attributes > _maximumAttributes) {
                        // The root belongs to every item of the entry, and its attributes can declare their namespaces.
                        if (!_rootSeen) throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxPropertiesPerItem), _attributes, _maximumAttributes);
                        Copy(index);
                        ReplaceTag();
                    }
                    _slash = value == '/';
                    break;
                case Markup.DoubleQuoted:
                case Markup.SingleQuoted:
                    index = Find(_markup == Markup.DoubleQuoted ? '"' : '\'', index);
                    if (index < count) _markup = Markup.Tag;
                    break;
                case Markup.Declaration:
                    // The XML reader refuses a document type, so nothing in one is counted.
                    _markup = value == '-' ? Markup.Comment : value == '[' ? Markup.CData : Markup.Text;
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
        if (!_omitting) Copy(count);

        int Find(char value, int from) {
            int found = Array.IndexOf(_characters, value, from, count - from);
            return found < 0 ? count : found;
        }

        void Copy(int end) {
            Reserve(end - start);
            Array.Copy(_characters, start, _output, _outputCount, end - start);
            _outputCount += end - start;
            start = end;
        }
    }

    /// <summary>
    /// Writes an empty element of the same local name with one attribute more than an item may have, so the field count refuses
    /// the item it belongs to and only that one. It has no prefix, because the tag it replaces can declare it behind the limit.
    /// </summary>
    private void ReplaceTag() {
        int nameEnd = _tagStart + 1;
        int nameStart = nameEnd;
        while (nameEnd < _outputCount && _output[nameEnd] is not (' ' or '\t' or '\r' or '\n')) {
            if (_output[nameEnd++] == ':') nameStart = nameEnd;
        }
        string name = new string(_output, nameStart, nameEnd - nameStart);
        _outputCount = _tagStart;
        Write("<" + name);
        for (int index = 0; index <= _maximumAttributes; index++) Write(" a" + index.ToString(CultureInfo.InvariantCulture) + "=\"\"");
        Write("/>");
        _tagStart = -1;
        _omitting = true;
        _omittedDepth = 0;
    }

    private void Write(string text) {
        Reserve(text.Length);
        text.CopyTo(0, _output, _outputCount, text.Length);
        _outputCount += text.Length;
    }

    private void Reserve(int count) {
        if (_output.Length - _outputCount < count) Array.Resize(ref _output, (int)Math.Max((long)_outputCount + count, Math.Min(2L * _output.Length, 0x7FFFFFC7)));
    }
}
