using System.Xml;

namespace OfficeIMO.Bibliography;

internal static class BibliographyReader {
    internal static BibliographyDocument Parse(string source, BibliographyFormat format, BibliographyLoadOptions? options, byte[]? originalBytes, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(source);
        options ??= new BibliographyLoadOptions();
        options.Validate();
        if (source.Length > options.MaxInputCharacters) throw new OfficeLimitExceededException(BibliographyDocument.LimitOwner, nameof(options.MaxInputCharacters), options.MaxInputCharacters, message: $"Bibliography input exceeds the configured {options.MaxInputCharacters} character limit.");
        cancellationToken.ThrowIfCancellationRequested();

        var diagnostics = new List<BibliographyDiagnostic>();
        var nativeEntries = new List<BibliographyNativeEntry>();
        bool cslJsonSingleObjectRoot = false;
        bool endNoteRecordsRoot = false;
        string? endNoteRootElementName = null;
        string? endNoteRecordsElementName = null;
        IList<BibliographyItem> items;
        switch (format) {
            case BibliographyFormat.BibTex:
            case BibliographyFormat.BibLatex:
                items = BibCodec.Parse(source, format, options, diagnostics, nativeEntries, cancellationToken);
                break;
            case BibliographyFormat.CslJson:
                items = CslJsonCodec.Parse(source, options, diagnostics, out cslJsonSingleObjectRoot, cancellationToken);
                break;
            case BibliographyFormat.Ris:
                items = TaggedCodec.ParseRis(source, options, diagnostics, cancellationToken);
                break;
            case BibliographyFormat.Nbib:
                items = TaggedCodec.ParseNbib(source, options, diagnostics, cancellationToken);
                break;
            case BibliographyFormat.EndNoteXml:
                items = EndNoteXmlCodec.Parse(source, options, diagnostics, nativeEntries, out endNoteRecordsRoot, out endNoteRootElementName, out endNoteRecordsElementName, cancellationToken);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(format), format, "Unknown bibliography format.");
        }

        return new BibliographyDocument(format, items, nativeEntries, source, originalBytes, diagnostics.AsReadOnly(), cslJsonSingleObjectRoot, endNoteRecordsRoot, endNoteRootElementName, endNoteRecordsElementName, cancellationToken);
    }
}

internal sealed class BibliographyLimitGuard {
    private readonly BibliographyLoadOptions _options;
    private int _items;
    private int _values;
    private long _expandedCharacters;

    internal BibliographyLimitGuard(BibliographyLoadOptions options) => _options = options;

    internal void AddItem(int offset) {
        _items++;
        if (_items > _options.MaxItemCount) throw Exceeded(nameof(_options.MaxItemCount), _options.MaxItemCount, offset, _items);
    }

    internal void AddValue(string? value, int offset) => AddValue(value?.Length ?? 0, offset);

    internal void AddValue(int valueLength, int offset) {
        _values++;
        if (_values > _options.MaxValueCount) throw Exceeded(nameof(_options.MaxValueCount), _options.MaxValueCount, offset, _values);
        CheckValueLength(valueLength, offset);
    }

    internal void CheckDepth(int depth, int offset) {
        if (depth > _options.MaxNestingDepth) throw Exceeded(nameof(_options.MaxNestingDepth), _options.MaxNestingDepth, offset, depth);
    }

    internal void CheckValueLength(string value, int offset) => CheckValueLength(value.Length, offset);

    internal void CheckValueLength(int length, int offset) {
        if (length > _options.MaxValueLength) throw ValueLengthExceeded(offset, length);
    }

    internal void CheckAdditionalValueLength(int currentLength, int additionalLength, int offset) {
        if (currentLength < 0 || additionalLength < 0 || currentLength > _options.MaxValueLength || additionalLength > _options.MaxValueLength - currentLength)
            throw ValueLengthExceeded(offset, (long)currentLength + additionalLength);
    }

    internal void AddExpandedCharacters(int length, int offset) {
        if (length < 0 || _expandedCharacters > _options.MaxInputCharacters - (long)length)
            throw Exceeded(nameof(_options.MaxInputCharacters), _options.MaxInputCharacters, offset, _expandedCharacters + length);
        _expandedCharacters += length;
    }

    internal OfficeLimitExceededException ValueLengthExceeded(int offset, long actual) =>
        Exceeded(nameof(_options.MaxValueLength), _options.MaxValueLength, offset, actual);

    internal static OfficeLimitExceededException Exceeded(string limitName, int limit, int offset, long? actual = null) =>
        new(BibliographyDocument.LimitOwner, limitName, limit, actual,
            $"Bibliography input exceeds {limitName} ({limit}) at character offset {offset}.");
}

internal sealed class BibliographyDiagnosticGuard {
    private readonly List<BibliographyDiagnostic> _diagnostics;
    private readonly int _maximumCount;

    internal BibliographyDiagnosticGuard(BibliographyLoadOptions options, List<BibliographyDiagnostic> diagnostics) {
        _maximumCount = options.MaxDiagnosticCount;
        _diagnostics = diagnostics;
    }

    internal void Add(BibliographyDiagnostic diagnostic) {
        if (_diagnostics.Count >= _maximumCount)
            throw BibliographyLimitGuard.Exceeded(nameof(BibliographyLoadOptions.MaxDiagnosticCount), _maximumCount, diagnostic.Offset, _diagnostics.Count + 1L);
        _diagnostics.Add(diagnostic);
    }
}

internal static class BibliographyFormatDetector {
    internal static bool TryDetectPath(string path, out BibliographyFormat format) {
        string extension = Path.GetExtension(path).ToLowerInvariant();
        switch (extension) {
            case ".bib": format = BibliographyFormat.BibLatex; return true;
            case ".json": format = BibliographyFormat.CslJson; return true;
            case ".ris": format = BibliographyFormat.Ris; return true;
            case ".nbib": case ".medline": format = BibliographyFormat.Nbib; return true;
            case ".xml": format = BibliographyFormat.EndNoteXml; return true;
            default: format = default; return false;
        }
    }

    internal static BibliographyFormat Detect(string source, BibliographyLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        options ??= new BibliographyLoadOptions();
        options.Validate();
        if (source.Length > options.MaxInputCharacters) throw new OfficeLimitExceededException(BibliographyDocument.LimitOwner, nameof(options.MaxInputCharacters), options.MaxInputCharacters, message: $"Bibliography input exceeds the configured {options.MaxInputCharacters} character limit.");
        cancellationToken.ThrowIfCancellationRequested();
        int start = SkipWhitespace(source, 0, cancellationToken);
        if (start < source.Length && source[start] == '%') {
            int bib = SkipLeadingComments(source, start, true, cancellationToken);
            if (StartsWith(source, bib, "@", StringComparison.Ordinal)) return BibliographyFormat.BibLatex;
            throw new FormatException("Bibliography format could not be detected. Pass an explicit BibliographyFormat.");
        }
        if (start + 1 < source.Length && source[start] == '/' && (source[start + 1] == '/' || source[start + 1] == '*')) {
            int json = SkipLeadingComments(source, start, false, cancellationToken);
            if (LooksLikeCsl(source, json)) return BibliographyFormat.CslJson;
            throw new FormatException("Bibliography format could not be detected. Pass an explicit BibliographyFormat.");
        }
        if (LooksLikeCsl(source, start)) return BibliographyFormat.CslJson;
        if (start < source.Length && source[start] == '<') {
            int xml = SkipLeadingXmlTrivia(source, start, cancellationToken);
            if (LooksLikeEndNoteRoot(source, xml, cancellationToken) || LooksLikeEndNoteRecordsContainer(source, options.MaxNestingDepth, cancellationToken)) return BibliographyFormat.EndNoteXml;
        }
        if (StartsWith(source, start, "@", StringComparison.Ordinal)) return BibliographyFormat.BibLatex;
        if (StartsWith(source, start, "TY  -", StringComparison.OrdinalIgnoreCase)) return BibliographyFormat.Ris;
        if (LooksLikeNbib(source, start, cancellationToken)) return BibliographyFormat.Nbib;
        throw new FormatException("Bibliography format could not be detected. Pass an explicit BibliographyFormat.");
    }

    private static bool LooksLikeNbib(string source, int position, CancellationToken cancellationToken) {
        while (position < source.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int lineEnd = FindLineBreak(source, position, cancellationToken);
            if (lineEnd < 0) lineEnd = source.Length;
            int contentStart = position;
            if (contentStart < lineEnd && source[contentStart] == '\uFEFF') contentStart++;
            int probe = contentStart;
            while (probe < lineEnd && char.IsWhiteSpace(source[probe])) probe++;
            if (probe == lineEnd) return false;
            if (probe != contentStart || !TryGetTaggedName(source, contentStart, lineEnd, out int nameStart, out int nameLength)) return false;
            if (IsTaggedName(source, nameStart, nameLength, "TY") || IsTaggedName(source, nameStart, nameLength, "ER")) return false;
            if (IsKnownNbibTag(source, nameStart, nameLength)) return true;
            if (lineEnd >= source.Length) return false;
            position = lineEnd + (source[lineEnd] == '\r' && lineEnd + 1 < source.Length && source[lineEnd + 1] == '\n' ? 2 : 1);
        }
        return false;
    }

    private static bool TryGetTaggedName(string source, int start, int end, out int nameStart, out int nameLength) {
        int dash = start;
        int maximumDash = Math.Min(end, start + 7);
        while (dash < maximumDash && source[dash] != '-') dash++;
        if (dash == start || dash >= maximumDash) { nameStart = 0; nameLength = 0; return false; }
        int nameEnd = dash;
        while (nameEnd > start && char.IsWhiteSpace(source[nameEnd - 1])) nameEnd--;
        nameStart = start;
        nameLength = nameEnd - start;
        if (nameLength < 2 || nameLength > 4) return false;
        for (int index = nameStart; index < nameEnd; index++) if (!char.IsLetterOrDigit(source[index])) return false;
        return true;
    }

    private static bool IsKnownNbibTag(string source, int start, int length) {
        string[] names = { "PMID", "OWN", "PT", "TI", "JT", "TA", "FAU", "AU", "CN", "DP", "VI", "IP", "PG", "AB", "LA", "LID", "AID", "IS", "OT", "MH", "GN" };
        for (int index = 0; index < names.Length; index++) if (IsTaggedName(source, start, length, names[index])) return true;
        return false;
    }

    private static bool IsTaggedName(string source, int start, int length, string expected) =>
        length == expected.Length && string.Compare(source, start, expected, 0, length, StringComparison.OrdinalIgnoreCase) == 0;

    private static int SkipLeadingComments(string source, int position, bool bibComments, CancellationToken cancellationToken) {
        while (position < source.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            position = SkipWhitespace(source, position, cancellationToken);
            if (bibComments && position < source.Length && source[position] == '%') {
                int end = FindLineBreak(source, position + 1, cancellationToken);
                position = end < 0 ? source.Length : end + 1;
                continue;
            }
            if (!bibComments && position + 1 < source.Length && source[position] == '/' && source[position + 1] == '/') {
                int end = FindLineBreak(source, position + 2, cancellationToken);
                position = end < 0 ? source.Length : end + 1;
                continue;
            }
            if (!bibComments && position + 1 < source.Length && source[position] == '/' && source[position + 1] == '*') {
                int end = FindSequence(source, position + 2, "*/", cancellationToken);
                if (end < 0) return position;
                position = end + 2;
                continue;
            }
            break;
        }
        return position;
    }

    private static int SkipLeadingXmlTrivia(string source, int position, CancellationToken cancellationToken) {
        while (position < source.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            position = SkipWhitespace(source, position, cancellationToken);
            if (StartsWith(source, position, "<!--", StringComparison.Ordinal)) {
                int end = FindSequence(source, position + 4, "-->", cancellationToken);
                if (end < 0) return position;
                position = end + 3;
                continue;
            }
            if (StartsWith(source, position, "<?", StringComparison.Ordinal)) {
                int end = FindSequence(source, position + 2, "?>", cancellationToken);
                if (end < 0) return position;
                position = end + 2;
                continue;
            }
            break;
        }
        return position;
    }

    private static bool LooksLikeCsl(string source, int position) =>
        StartsWith(source, position, "[", StringComparison.Ordinal) || StartsWith(source, position, "{", StringComparison.Ordinal);

    private static bool LooksLikeEndNoteRoot(string source, int position, CancellationToken cancellationToken) {
        if (position < 0 || position >= source.Length || source[position] != '<' || position + 1 >= source.Length) return false;
        int nameStart = position + 1;
        if (source[nameStart] == '/' || source[nameStart] == '!' || source[nameStart] == '?') return false;
        int nameEnd = nameStart;
        while (nameEnd < source.Length && !char.IsWhiteSpace(source[nameEnd]) && source[nameEnd] != '/' && source[nameEnd] != '>') {
            if (((nameEnd - nameStart) & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            nameEnd++;
        }
        if (nameEnd == nameStart) return false;
        int localStart = nameStart;
        for (int index = nameStart; index < nameEnd; index++) if (source[index] == ':') localStart = index + 1;
        int localLength = nameEnd - localStart;
        return localLength == 3 && string.Compare(source, localStart, "xml", 0, 3, StringComparison.OrdinalIgnoreCase) == 0 ||
            localLength == 7 && string.Compare(source, localStart, "records", 0, 7, StringComparison.OrdinalIgnoreCase) == 0;
    }

    private static bool LooksLikeEndNoteRecordsContainer(string source, int maximumNestingDepth, CancellationToken cancellationToken) {
        try {
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreComments = true, IgnoreProcessingInstructions = true };
            using var textReader = new EndNoteCancellableTextReader(source, cancellationToken);
            using XmlReader reader = XmlReader.Create(textReader, settings);
            while (reader.Read()) {
                cancellationToken.ThrowIfCancellationRequested();
                if (reader.Depth > maximumNestingDepth) throw new OfficeLimitExceededException(BibliographyDocument.LimitOwner, nameof(BibliographyLoadOptions.MaxNestingDepth), maximumNestingDepth, message: $"Bibliography input exceeds the configured nesting depth of {maximumNestingDepth}.");
                if (reader.NodeType != XmlNodeType.Element) continue;
                int rootDepth = reader.Depth;
                string rootNamespace = reader.NamespaceURI;
                if (string.Equals(reader.LocalName, "xml", StringComparison.OrdinalIgnoreCase) || string.Equals(reader.LocalName, "records", StringComparison.OrdinalIgnoreCase)) return true;
                if (reader.IsEmptyElement) return false;
                while (reader.Read()) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (reader.Depth > maximumNestingDepth) throw new OfficeLimitExceededException(BibliographyDocument.LimitOwner, nameof(BibliographyLoadOptions.MaxNestingDepth), maximumNestingDepth, message: $"Bibliography input exceeds the configured nesting depth of {maximumNestingDepth}.");
                    if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == rootDepth) return false;
                    if (reader.NodeType == XmlNodeType.Element && reader.Depth == rootDepth + 1 && string.Equals(reader.LocalName, "records", StringComparison.OrdinalIgnoreCase) && string.Equals(reader.NamespaceURI, rootNamespace, StringComparison.Ordinal)) return true;
                }
                return false;
            }
        } catch (XmlException) {
            return false;
        }
        return false;
    }

    private static bool StartsWith(string source, int position, string value, StringComparison comparison) =>
        position >= 0 && position <= source.Length - value.Length && string.Compare(source, position, value, 0, value.Length, comparison) == 0;

    private static int SkipWhitespace(string source, int position, CancellationToken cancellationToken) {
        int start = position;
        while (position < source.Length && (char.IsWhiteSpace(source[position]) || source[position] == '\uFEFF')) {
            if (((position - start) & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            position++;
        }
        return position;
    }

    private static int FindLineBreak(string source, int position, CancellationToken cancellationToken) {
        int start = position;
        while (position < source.Length) {
            if (((position - start) & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (source[position] == '\r' || source[position] == '\n') return position;
            position++;
        }
        return -1;
    }

    private static int FindSequence(string source, int position, string value, CancellationToken cancellationToken) {
        int start = position;
        while (position <= source.Length - value.Length) {
            if (((position - start) & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (StartsWith(source, position, value, StringComparison.Ordinal)) return position;
            position++;
        }
        return -1;
    }
}
