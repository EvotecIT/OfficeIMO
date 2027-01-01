using OfficeIMO.Html.Dom;
using System.Text.RegularExpressions;

namespace OfficeIMO.Html;

/// <summary>Canonical bounded-prefix encoding resolution for HTML, CSS, and textual data URIs.</summary>
internal sealed partial class HtmlTextEncodingResolver {
    private const int HtmlPrescanLength = 1024;
    // Like a browser deciding from its first network chunks, the UTF-8 check reads a bounded window, so an oversized
    // input is never scanned in full before the conversion limits apply. A later invalid byte decodes as U+FFFD.
    private const int DefaultEncodingSniffLength = 1024 * 1024;

    // Text that is not UTF-8 needs its declaration, so the search goes on this far when the first bytes have none.
    private const int LateDeclarationLength = 64 * 1024;
    private const int CssSniffLength = 4096;
    private static readonly Encoding Utf8 = new UTF8Encoding(false);
    // Compiled regexes are emitted and jitted on first use, which every fresh process pays for;
    // the source generator builds the same matcher at compile time.
#if NET7_0_OR_GREATER
    [GeneratedRegex("^@charset \\\"([^\\\"]+)\\\";", RegexOptions.CultureInvariant)]
    private static partial Regex CssCharsetGenerated();
    private static Regex CssCharset => CssCharsetGenerated();
#else
    private static readonly Regex CssCharset = new(
        "^@charset \\\"([^\\\"]+)\\\";",
        RegexOptions.CultureInvariant | RegexOptions.Compiled);
#endif

    internal static HtmlTextEncodingResolver Default { get; } = new HtmlTextEncodingResolver(Providers.AngleSharpEncodingProvider.Instance);
    private readonly IHtmlEncodingProvider _provider;
    private readonly int _sniffLength;

    /// <param name="provider">Resolves declared charset labels.</param>
    /// <param name="maxInputCharacters">The caller's source character limit. The UTF-8 check stops once the bytes read
    /// could no longer fit in it, because the read that follows rejects such an input anyway.</param>
    internal HtmlTextEncodingResolver(IHtmlEncodingProvider provider, int? maxInputCharacters = null) {
        _provider = provider ?? throw new ArgumentNullException(nameof(provider));
        // Every UTF-16 code unit takes at most three UTF-8 bytes.
        _sniffLength = maxInputCharacters is int max
            ? (int)Math.Min(DefaultEncodingSniffLength, Math.Max(0L, max) * 3L + 4L)
            : DefaultEncodingSniffLength;
    }

    internal Encoding ResolveHtmlEncoding(Stream stream, Encoding? explicitEncoding = null, Encoding? fallbackEncoding = null) {
        ArgumentNullException.ThrowIfNull(stream);
        if (explicitEncoding != null) return explicitEncoding;
        if (!stream.CanSeek) return fallbackEncoding ?? Utf8;

        long position = stream.Position;
        try {
            stream.Position = 0;
            var prefix = new byte[HtmlPrescanLength];
            int count = ReadPrefix(stream, prefix);
            return ResolveHtmlEncoding(prefix, count) ?? fallbackEncoding ?? DefaultEncoding(Sniff(prefix, count, stream));
        } finally {
            stream.Position = position;
        }
    }

    internal Encoding ResolveHtmlTransportEncoding(Stream stream, string transportCharset) {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentException.ThrowIfNullOrWhiteSpace(transportCharset);
        if (!stream.CanSeek) return NormalizeHtmlDeclaredEncoding(GetEncoding(transportCharset));

        long position = stream.Position;
        try {
            stream.Position = 0;
            var prefix = new byte[HtmlPrescanLength];
            int count = ReadPrefix(stream, prefix);
            return ResolveBomEncoding(prefix, count)
                ?? NormalizeHtmlDeclaredEncoding(GetEncoding(transportCharset));
        } finally {
            stream.Position = position;
        }
    }

    internal Stream PrepareHtmlStream(Stream stream, Encoding? explicitEncoding, out Encoding encoding) {
        ArgumentNullException.ThrowIfNull(stream);
        if (explicitEncoding != null || stream.CanSeek) {
            encoding = ResolveHtmlEncoding(stream, explicitEncoding);
            return stream;
        }

        var prefix = new byte[HtmlPrescanLength];
        int count = ReadPrefix(stream, prefix);
        Encoding? declared = ResolveHtmlEncoding(prefix, count);
        if (declared != null) {
            encoding = declared;
            return new PrefixReplayStream(prefix, count, stream);
        }
        Utf8Sniffer sniffer = Sniff(prefix, count, stream);
        encoding = DefaultEncoding(sniffer);
        return new PrefixReplayStream(sniffer.Bytes, sniffer.Count, stream);
    }

    /// <summary>Whether the beginning of a document names its encoding, with a byte order mark or a declaration.</summary>
    internal bool DeclaresHtmlEncoding(byte[] bytes, int count) => ResolveHtmlEncoding(bytes, Math.Min(count, HtmlPrescanLength)) != null
        || PrescanHtmlEncoding(bytes, Math.Min(count, LateDeclarationLength), skipRawText: true) != null;

    internal async Task<(Stream Stream, Encoding Encoding)> PrepareHtmlStreamAsync(
        Stream stream,
        Encoding? explicitEncoding,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        if (explicitEncoding != null) return (stream, explicitEncoding);
        if (stream.CanSeek) {
            long position = stream.Position;
            try {
                stream.Position = 0;
                var seekablePrefix = new byte[HtmlPrescanLength];
                int seekableCount = await ReadPrefixAsync(stream, seekablePrefix, cancellationToken).ConfigureAwait(false);
                return (stream, ResolveHtmlEncoding(seekablePrefix, seekableCount)
                    ?? DefaultEncoding(await SniffAsync(seekablePrefix, seekableCount, stream, cancellationToken).ConfigureAwait(false)));
            } finally {
                stream.Position = position;
            }
        }

        var prefix = new byte[HtmlPrescanLength];
        int count = await ReadPrefixAsync(stream, prefix, cancellationToken).ConfigureAwait(false);
        Encoding? declared = ResolveHtmlEncoding(prefix, count);
        if (declared != null) return (new PrefixReplayStream(prefix, count, stream), declared);
        Utf8Sniffer sniffer = await SniffAsync(prefix, count, stream, cancellationToken).ConfigureAwait(false);
        return (new PrefixReplayStream(sniffer.Bytes, sniffer.Count, stream), DefaultEncoding(sniffer));
    }

    internal Encoding ResolveDataUriEncoding(string metadata) {
        string? charset = ReadContentTypeCharset(metadata);
        return charset == null ? Utf8 : GetEncoding(charset);
    }

    internal bool HasDataUriCharset(string metadata) => ReadContentTypeCharset(metadata) != null;

    internal bool TryDecodeCss(byte[] bytes, string? contentType, out string css) {
        ArgumentNullException.ThrowIfNull(bytes);
        try {
            Encoding encoding = ResolveBomEncoding(bytes)
                ?? ResolveContentTypeCharsetEncoding(contentType)
                ?? ResolveCharsetEncoding(CssCharset, GetAsciiPrefix(bytes))
                ?? new UTF8Encoding(false, true);
            int preambleLength = GetPreambleLength(bytes, encoding);
            css = encoding.GetString(bytes, preambleLength, bytes.Length - preambleLength);
            return true;
        } catch (DecoderFallbackException) {
            css = string.Empty;
            return false;
        } catch (ArgumentException) {
            css = string.Empty;
            return false;
        } catch (FormatException) {
            css = string.Empty;
            return false;
        } catch (NotSupportedException) {
            css = string.Empty;
            return false;
        }
    }

    internal string DecodeCss(byte[] bytes, string? contentType = null) {
        if (TryDecodeCss(bytes, contentType, out string css)) return css;
        throw new DecoderFallbackException("The stylesheet encoding is unsupported or its byte sequence is invalid.");
    }

    // Without a BOM or a declaration, WHATWG encoding sniffing ends with the user agent's tentative encoding.
    // Browsers keep UTF-8 for bytes that are valid UTF-8 and otherwise use the legacy default, windows-1252, so a
    // meta-less page saved by an older Western editor no longer turns its accented letters into U+FFFD.
    // The check covers the same bounded window whether or not the stream can seek.
    private Utf8Sniffer Sniff(byte[] prefix, int count, Stream rest) {
        var sniffer = new Utf8Sniffer(prefix, count, _sniffLength, ended: count < prefix.Length);
        while (sniffer.NeedsMore) {
            int length = sniffer.Reserve();
            sniffer.Accept(rest.Read(sniffer.Bytes, sniffer.Count, length));
        }
        return sniffer;
    }

    private async Task<Utf8Sniffer> SniffAsync(byte[] prefix, int count, Stream rest, CancellationToken cancellationToken) {
        var sniffer = new Utf8Sniffer(prefix, count, _sniffLength, ended: count < prefix.Length);
        while (sniffer.NeedsMore) {
            int length = sniffer.Reserve();
            sniffer.Accept(await rest.ReadAsync(sniffer.Bytes, sniffer.Count, length, cancellationToken).ConfigureAwait(false));
        }
        return sniffer;
    }

    private Encoding DefaultEncoding(Utf8Sniffer sniffer) {
        if (sniffer.IsUtf8) return Utf8;
        if (PrescanHtmlEncoding(sniffer.Bytes, Math.Min(sniffer.Count, LateDeclarationLength), skipRawText: true) is { } declared) return WithReplacementDecoderFallback(declared);
        // A provider without windows-1252 keeps the earlier result: UTF-8 with replacement characters.
        Encoding? legacy = ResolveHtmlLabel("windows-1252");
        return legacy == null ? Utf8 : WithReplacementDecoderFallback(legacy);
    }

    // Holds the bytes it has read so a forward-only stream can replay them. It reads one byte past the bound, so a
    // window cut short by the bound is told apart from an input that ends there.
    private sealed class Utf8Sniffer {
        private readonly Decoder _decoder = new UTF8Encoding(false, true).GetDecoder();
        private readonly int _limit;
        private char[] _characters = new char[1];
        private bool _invalid;
        private bool _ended;

        internal Utf8Sniffer(byte[] prefix, int count, int limit, bool ended) {
            _limit = limit;
            _ended = ended;
            Bytes = prefix;
            Check(0, count);
            Count = count;
        }

        internal byte[] Bytes { get; private set; }
        internal int Count { get; private set; }
        internal bool NeedsMore => !_ended && Count <= _limit && (!_invalid || Count < LateDeclarationLength);

        internal int Reserve() {
            int length = Math.Min(16 * 1024, _limit + 1 - Count);
            if (Bytes.Length - Count < length) {
                var grown = new byte[Math.Min(Math.Max(Bytes.Length * 2, Count + length), _limit + 1)];
                Buffer.BlockCopy(Bytes, 0, grown, 0, Count);
                Bytes = grown;
            }
            return length;
        }

        internal void Accept(int read) {
            if (read <= 0) {
                _ended = true;
                return;
            }
            Check(Count, read);
            Count += read;
        }

        // An input that ends inside the window must not stop in the middle of a character.
        internal bool IsUtf8 {
            get {
                if (_invalid) return false;
                if (!_ended || Count > _limit) return true;
                try {
                    _decoder.GetChars(Array.Empty<byte>(), 0, 0, _characters, 0, flush: true);
                    return true;
                } catch (DecoderFallbackException) {
                    return false;
                }
            }
        }

        private void Check(int offset, int count) {
            int checkedCount = Math.Min(offset + count, _limit) - offset;
            if (_invalid || checkedCount <= 0) return;
            if (_characters.Length < checkedCount + 1) _characters = new char[checkedCount + 1];
            try {
                _decoder.GetChars(Bytes, offset, checkedCount, _characters, 0, flush: false);
            } catch (DecoderFallbackException) {
                _invalid = true;
            }
        }
    }

    private Encoding? ResolveHtmlEncoding(byte[] prefix, int count) {
        Encoding? encoding = ResolveBomEncoding(prefix, count)
            ?? PrescanHtmlEncoding(prefix, count);
        return encoding == null ? null : WithReplacementDecoderFallback(encoding);
    }

    private Encoding? PrescanHtmlEncoding(byte[] bytes, int count, bool skipRawText = false) {
        if (StartsWith(bytes, count, 0, 0x3C, 0x00, 0x3F, 0x00, 0x78, 0x00)) {
            return new UnicodeEncoding(false, false, true);
        }
        if (StartsWith(bytes, count, 0, 0x00, 0x3C, 0x00, 0x3F, 0x00, 0x78)) {
            return new UnicodeEncoding(true, false, true);
        }

        int position = 0;
        // Only in SVG and MathML can an element end in its own start tag, such as <title/>.
        int foreignDepth = 0;
        while (position < count) {
            if (StartsWith(bytes, count, position, 0x3C, 0x21, 0x2D, 0x2D)) {
                int commentEnd = FindSequence(bytes, position + 4, count, 0x2D, 0x2D, 0x3E);
                if (commentEnd < 0) return null;
                position = commentEnd + 3;
                continue;
            }

            if (IsMetaStart(bytes, count, position)) {
                position += 5;
                Encoding? encoding = PrescanMetaAttributes(bytes, count, ref position);
                if (encoding != null) return NormalizeHtmlDeclaredEncoding(encoding);
                if (position >= count) return null;
                position++;
                continue;
            }

            if (IsTagStart(bytes, count, position)) {
                string? rawText = skipRawText ? RawTextElements.FirstOrDefault(name => IsElementStart(bytes, count, position, name)) : null;
                int foreign = !skipRawText ? 0
                    : IsElementStart(bytes, count, position, "svg") || IsElementStart(bytes, count, position, "math") ? 1
                    : IsElementStart(bytes, count, position, "/svg") || IsElementStart(bytes, count, position, "/math") ? -1 : 0;
                position++;
                if (position < count && bytes[position] == 0x2F) position++;
                while (position < count && !IsHtmlSpace(bytes[position]) && bytes[position] != 0x3E) position++;
                while (TryReadPrescanAttribute(bytes, count, ref position, out _, out _)) { }
                if (position >= count) return null;
                bool selfClosing = bytes[position - 1] == 0x2F;
                position++;
                if (foreign < 0 || !selfClosing) foreignDepth = Math.Max(0, foreignDepth + foreign);
                if (rawText != null && !(selfClosing && foreignDepth > 0)) {
                    // Markup in a script or a style sheet is only text.
                    string end = "/" + rawText;
                    while (position < count && !(bytes[position] == 0x3C && IsElementStart(bytes, count, position, end))) position++;
                }
                continue;
            }

            if (StartsWith(bytes, count, position, 0x3C, 0x21)
                || StartsWith(bytes, count, position, 0x3C, 0x2F)
                || StartsWith(bytes, count, position, 0x3C, 0x3F)) {
                int tagEnd = Array.IndexOf(bytes, (byte)0x3E, position + 2, count - position - 2);
                if (tagEnd < 0) return null;
                position = tagEnd + 1;
                continue;
            }

            position++;
        }
        return null;
    }

    private Encoding? PrescanMetaAttributes(byte[] bytes, int count, ref int position) {
        var attributeNames = new HashSet<string>(StringComparer.Ordinal);
        bool gotPragma = false;
        bool? needPragma = null;
        Encoding? charset = null;
        bool charsetFailed = false;

        while (TryReadPrescanAttribute(bytes, count, ref position, out string name, out string value)) {
            if (!attributeNames.Add(name)) continue;
            if (name == "http-equiv") {
                if (value == "content-type") gotPragma = true;
            } else if (name == "content") {
                Encoding? contentEncoding = _provider.ResolveMetaContent(value);
                if (contentEncoding != null && charset == null && !charsetFailed) {
                    charset = contentEncoding;
                    needPragma = true;
                }
            } else if (name == "charset") {
                charset = ResolveHtmlLabel(value);
                charsetFailed = charset == null;
                needPragma = false;
            }
        }

        if (needPragma == null || needPragma == true && !gotPragma || charsetFailed) return null;
        return charset;
    }

    private bool TryReadPrescanAttribute(
        byte[] bytes,
        int count,
        ref int position,
        out string name,
        out string value) {
        name = string.Empty;
        value = string.Empty;
        while (position < count && (IsHtmlSpace(bytes[position]) || bytes[position] == 0x2F)) position++;
        if (position >= count || bytes[position] == 0x3E) return false;

        var nameBuilder = new StringBuilder();
        while (position < count) {
            byte current = bytes[position];
            if (current == 0x3D && nameBuilder.Length > 0) {
                position++;
                break;
            }
            if (IsHtmlSpace(current)) {
                while (position < count && IsHtmlSpace(bytes[position])) position++;
                if (position >= count || bytes[position] != 0x3D) {
                    name = nameBuilder.ToString();
                    return name.Length > 0;
                }
                position++;
                break;
            }
            if (current == 0x2F || current == 0x3E) {
                name = nameBuilder.ToString();
                return name.Length > 0;
            }
            nameBuilder.Append((char)ToLowerAscii(current));
            position++;
        }
        if (position > count) return false;

        while (position < count && IsHtmlSpace(bytes[position])) position++;
        if (position >= count) return false;
        name = nameBuilder.ToString();
        if (bytes[position] == 0x3E) return name.Length > 0;

        var valueBuilder = new StringBuilder();
        byte quote = bytes[position];
        if (quote == 0x22 || quote == 0x27) {
            position++;
            while (position < count && bytes[position] != quote) {
                valueBuilder.Append((char)ToLowerAscii(bytes[position]));
                position++;
            }
            if (position >= count) return false;
            position++;
        } else {
            while (position < count && !IsHtmlSpace(bytes[position]) && bytes[position] != 0x3E) {
                valueBuilder.Append((char)ToLowerAscii(bytes[position]));
                position++;
            }
        }
        value = valueBuilder.ToString();
        return name.Length > 0;
    }

    private Encoding? ResolveHtmlLabel(string label) => _provider.ResolveLabel(label);

    private Encoding NormalizeHtmlDeclaredEncoding(Encoding encoding) =>
        IsUtf16(encoding) ? Utf8 : encoding;

    private static readonly string[] RawTextElements = { "script", "style", "title", "textarea", "xmp", "iframe", "noembed", "noframes" };

    private bool IsMetaStart(byte[] bytes, int count, int position) =>
        StartsWithAsciiCaseInsensitive(bytes, count, position, "<meta")
        && position + 5 < count
        && (IsHtmlSpace(bytes[position + 5]) || bytes[position + 5] == 0x2F);

    private bool IsElementStart(byte[] bytes, int count, int position, string name) {
        int end = position + 1 + name.Length;
        return end < count && StartsWithAsciiCaseInsensitive(bytes, count, position + 1, name)
            && (IsHtmlSpace(bytes[end]) || bytes[end] == 0x2F || bytes[end] == 0x3E);
    }

    private bool IsTagStart(byte[] bytes, int count, int position) {
        if (position >= count || bytes[position] != 0x3C) return false;
        int namePosition = position + 1;
        if (namePosition < count && bytes[namePosition] == 0x2F) namePosition++;
        return namePosition < count && IsAsciiAlpha(bytes[namePosition]);
    }

    private bool StartsWithAsciiCaseInsensitive(byte[] bytes, int count, int position, string value) {
        if (position < 0 || count - position < value.Length) return false;
        for (int index = 0; index < value.Length; index++) {
            if (ToLowerAscii(bytes[position + index]) != (byte)value[index]) return false;
        }
        return true;
    }

    private bool StartsWith(byte[] bytes, int count, int position, params byte[] value) {
        if (position < 0 || count - position < value.Length) return false;
        for (int index = 0; index < value.Length; index++) {
            if (bytes[position + index] != value[index]) return false;
        }
        return true;
    }

    private int FindSequence(byte[] bytes, int start, int end, params byte[] value) {
        for (int position = start; position <= end - value.Length; position++) {
            if (StartsWith(bytes, end, position, value)) return position;
        }
        return -1;
    }

    private bool IsHtmlSpace(byte value) =>
        value == 0x09 || value == 0x0A || value == 0x0C || value == 0x0D || value == 0x20;

    private bool IsAsciiAlpha(byte value) =>
        value >= 0x41 && value <= 0x5A || value >= 0x61 && value <= 0x7A;

    private byte ToLowerAscii(byte value) =>
        value >= 0x41 && value <= 0x5A ? (byte)(value + 0x20) : value;

    private Encoding? ResolveBomEncoding(byte[] bytes, int? count = null) {
        int length = count ?? bytes.Length;
        if (length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) return new UTF8Encoding(true, true);
        if (length >= 4 && bytes[0] == 0xFF && bytes[1] == 0xFE && bytes[2] == 0x00 && bytes[3] == 0x00) {
            return new UTF32Encoding(false, true, true);
        }
        if (length >= 4 && bytes[0] == 0x00 && bytes[1] == 0x00 && bytes[2] == 0xFE && bytes[3] == 0xFF) {
            return new UTF32Encoding(true, true, true);
        }
        if (length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE) return new UnicodeEncoding(false, true, true);
        if (length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF) return new UnicodeEncoding(true, true, true);
        return null;
    }

    private Encoding? ResolveCharsetEncoding(Regex pattern, string? source) {
        string? charset = ReadCharset(pattern, source);
        return charset == null ? null : NormalizeCssDeclaredEncoding(GetEncoding(charset));
    }

    private Encoding? ResolveContentTypeCharsetEncoding(string? source) {
        string? charset = ReadContentTypeCharset(source);
        return charset == null ? null : NormalizeCssDeclaredEncoding(GetEncoding(charset));
    }

    private Encoding NormalizeCssDeclaredEncoding(Encoding encoding) =>
        IsUtf16(encoding) ? new UTF8Encoding(false, true) : encoding;

    private string? ReadContentTypeCharset(string? source) {
        if (string.IsNullOrWhiteSpace(source)) return null;
        int position = 0;
        while (position < source!.Length) {
            if (source[position] == ';') position++;
            while (position < source.Length && IsHttpWhitespace(source[position])) position++;
            int nameStart = position;
            while (position < source.Length && source[position] != ';' && source[position] != '=') position++;
            if (position >= source.Length) return null;
            if (source[position] == ';') continue;

            int nameEnd = position;
            while (nameEnd > nameStart && IsHttpWhitespace(source[nameEnd - 1])) nameEnd--;
            bool isCharset = string.Equals(source.Substring(nameStart, nameEnd - nameStart), "charset",
                StringComparison.OrdinalIgnoreCase);
            position++;
            while (position < source.Length && IsHttpWhitespace(source[position])) position++;

            if (position < source.Length && source[position] == '"') {
                position++;
                var value = new StringBuilder();
                bool closedQuote = false;
                while (position < source.Length) {
                    char current = source[position++];
                    if (current == '"') {
                        closedQuote = true;
                        break;
                    }
                    if (current == '\\' && position < source.Length) current = source[position++];
                    value.Append(current);
                }
                if (!closedQuote) {
                    throw new FormatException("Unterminated quoted Content-Type parameter.");
                }
                if (isCharset && value.Length > 0) return value.ToString();
                while (position < source.Length && source[position] != ';') position++;
                continue;
            }

            int valueStart = position;
            while (position < source.Length && source[position] != ';') position++;
            int valueEnd = position;
            while (valueEnd > valueStart && IsHttpWhitespace(source[valueEnd - 1])) valueEnd--;
            if (isCharset && valueEnd > valueStart) {
                return source.Substring(valueStart, valueEnd - valueStart);
            }
        }
        return null;
    }

    private bool IsHttpWhitespace(char value) =>
        value == ' ' || value == '\t' || value == '\r' || value == '\n';

    private string? ReadCharset(Regex pattern, string? source) {
        if (string.IsNullOrWhiteSpace(source)) return null;
        Match match = pattern.Match(source!);
        return match.Success ? match.Groups[1].Value.Trim() : null;
    }

    private Encoding GetEncoding(string charset) {
        string label = charset.Trim();
        Encoding? encoding = ResolveHtmlLabel(label);
        if (encoding == null) throw new ArgumentException($"Unsupported character encoding label '{label}'.", nameof(charset));
        var strict = (Encoding)encoding.Clone();
        strict.EncoderFallback = EncoderFallback.ExceptionFallback;
        strict.DecoderFallback = DecoderFallback.ExceptionFallback;
        return strict;
    }

    private Encoding WithReplacementDecoderFallback(Encoding encoding) {
        var replacement = (Encoding)encoding.Clone();
        replacement.DecoderFallback = new DecoderReplacementFallback("\uFFFD");
        return replacement;
    }

    private string GetAsciiPrefix(byte[] bytes) =>
        Encoding.ASCII.GetString(bytes, 0, Math.Min(bytes.Length, CssSniffLength));

    private bool IsUtf16(Encoding encoding) => encoding.CodePage == 1200 || encoding.CodePage == 1201;

    private int GetPreambleLength(byte[] bytes, Encoding encoding) {
        byte[] preamble = encoding.GetPreamble();
        if (preamble.Length == 0 || bytes.Length < preamble.Length) return 0;
        for (int index = 0; index < preamble.Length; index++) {
            if (bytes[index] != preamble[index]) return 0;
        }
        return preamble.Length;
    }

    private int ReadPrefix(Stream stream, byte[] prefix) {
        int count = 0;
        while (count < prefix.Length) {
            int read = stream.Read(prefix, count, prefix.Length - count);
            if (read == 0) break;
            count += read;
        }
        return count;
    }

    private static async Task<int> ReadPrefixAsync(Stream stream, byte[] prefix, CancellationToken cancellationToken) {
        int count = 0;
        while (count < prefix.Length) {
            int read = await stream.ReadAsync(prefix, count, prefix.Length - count, cancellationToken).ConfigureAwait(false);
            if (read == 0) break;
            count += read;
        }
        return count;
    }

    private sealed class PrefixReplayStream : Stream {
        private readonly byte[] _prefix;
        private readonly int _prefixLength;
        private readonly Stream _remainder;
        private int _prefixPosition;

        internal PrefixReplayStream(byte[] prefix, int prefixLength, Stream remainder) {
            _prefix = prefix;
            _prefixLength = prefixLength;
            _remainder = remainder;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count) {
            ValidateReadArguments(buffer, offset, count);
            int copied = CopyPrefix(buffer, offset, count);
            return copied == count ? copied : copied + _remainder.Read(buffer, offset + copied, count - copied);
        }

        public override async Task<int> ReadAsync(
            byte[] buffer,
            int offset,
            int count,
            CancellationToken cancellationToken) {
            ValidateReadArguments(buffer, offset, count);
            int copied = CopyPrefix(buffer, offset, count);
            if (copied == count) return copied;
            int read = await _remainder.ReadAsync(
                buffer,
                offset + copied,
                count - copied,
                cancellationToken).ConfigureAwait(false);
            return copied + read;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        private int CopyPrefix(byte[] buffer, int offset, int count) {
            int available = _prefixLength - _prefixPosition;
            int copied = Math.Min(available, count);
            if (copied > 0) {
                Buffer.BlockCopy(_prefix, _prefixPosition, buffer, offset, copied);
                _prefixPosition += copied;
            }
            return copied;
        }

        private static void ValidateReadArguments(byte[] buffer, int offset, int count) {
            ArgumentNullException.ThrowIfNull(buffer);
            ArgumentOutOfRangeException.ThrowIfNegative(offset);
            ArgumentOutOfRangeException.ThrowIfNegative(count);
            if (buffer.Length - offset < count) throw new ArgumentException("The offset and count exceed the buffer length.");
        }
    }
}
