namespace OfficeIMO.Pdf;

// Objects inside object streams are validated at load and built on first use. The scan accepts an object only
// when the parser would return a complete dictionary or array, and then records what the load-time passes need from it.
// Anything else - incomplete syntax, duplicate keys, escaped or non-ASCII names, limit failures - is
// left to the eager parser, so its result and diagnostics stay exactly as before.
internal static partial class PdfSyntax {
    private const int MaximumScannedKeysPerDictionary = 64;

    internal static PdfObject ParseDeferredObject(PdfByteContentText text, int start, int length, PdfReadLimits limits) =>
        ParseTopLevelObject(text, start, length, limits, trackEncodedStringSourceSpans: false, CancellationToken.None)
        ?? throw new InvalidOperationException("A deferred PDF object no longer parses as it did when it was validated.");

    internal static PdfObject ParseDeferredClassicDictionary(PdfByteContentText text, int start, int length, PdfReadLimits limits) =>
        ParseDictionary(text, start, length, limits, cancellationToken: CancellationToken.None);

    // A top-level indirect object of the input file whose value is a dictionary that the eager load would store
    // as is: complete syntax, no stream and nothing but whitespace or comments before endobj. The summary spans
    // the text between << and >>, the same text the eager load passes to ParseDictionary.
    private static bool TryScanDeferrableClassicDictionary(
        PdfByteContentText text,
        int dictionaryStart,
        int dictionaryEnd,
        int objectEnd,
        int bodyEnd,
        PdfReadLimits limits,
        DeferredObjectScan scan,
        out PdfDeferredObjectSummary summary,
        CancellationToken cancellationToken) {
        summary = null!;
        if (IndexOfKeywordCancellable(text, "stream", dictionaryEnd, objectEnd, cancellationToken) >= 0 ||
            SkipWhitespaceAndComments(text, dictionaryEnd, bodyEnd, cancellationToken) < bodyEnd) return false;
        int contentStart = dictionaryStart + 2;
        int contentLength = dictionaryEnd - contentStart;
        scan.Reset();
        try {
            if (contentLength > limits.MaxObjectCharacters || !(text.TryGetWholeArray(out byte[]? array)
                ? ScanDictionary(new PdfByteArrayContentText(array!), contentStart, contentLength, limits, scan, cancellationToken)
                : ScanDictionary(text, contentStart, contentLength, limits, scan, cancellationToken))) return false;
        } catch (Exception exception) when (exception is not OperationCanceledException and not OutOfMemoryException) {
            // The eager parser reproduces the same failure, or the same limit exception, for this object.
            return false;
        }

        summary = scan.CreateSummary(contentStart, contentLength);
        return true;
    }

    private static bool TryScanDeferrableObject(
        byte[] data,
        int start,
        int length,
        PdfReadLimits limits,
        DeferredObjectScan scan,
        out PdfDeferredObjectSummary summary,
        CancellationToken cancellationToken) {
        summary = null!;
        if (length > limits.MaxObjectCharacters) return false;
        var text = new PdfByteContentText(data);
        int end = start + length;
        int first = start;
        while (first < end && char.IsWhiteSpace(text[first])) first++;
        int trimmedLength = end - first;
        if (trimmedLength < 2) return false;
        scan.Reset();
        try {
            if (text[first] == '<' && text[first + 1] == '<') {
                int dictEnd = FindDictEnd(text, first, end, cancellationToken);
                if (dictEnd <= first || SkipWhitespaceAndComments(text, dictEnd, end, cancellationToken) < end) return false;
                int dictionaryCharacters = dictEnd - (first + 2);
                if (dictionaryCharacters > limits.MaxObjectCharacters) return false;
                if (!ScanDictionary(new PdfByteArrayContentText(data), first + 2, dictionaryCharacters, limits, scan, cancellationToken)) return false;
            } else if (text[first] == '[') {
                var reader = new CompleteObjectReader<PdfByteArrayContentText>(new PdfByteArrayContentText(data), first, end, limits,
                    trackStringSpans: false, trackStringOffsets: false, entries: null, items: null, cancellationToken);
                if (!reader.ScanTopLevelArray(scan)) return false;
            } else {
                // Scalars are cheap to build and are left to the eager parser.
                return false;
            }
        } catch (Exception exception) when (exception is not OperationCanceledException and not OutOfMemoryException) {
            // The eager parser reproduces the same failure, or the same limit exception, for this object.
            return false;
        }

        summary = scan.CreateSummary(start, length);
        return true;
    }

    private static bool ScanDictionary<TText>(TText text, int start, int length, PdfReadLimits limits, DeferredObjectScan scan,
        CancellationToken cancellationToken) where TText : struct, IPdfContentText =>
        new CompleteObjectReader<TText>(text, start, start + length, limits, trackStringSpans: false, trackStringOffsets: false,
            entries: null, items: null, cancellationToken).ScanDictionary(scan, 0, topLevel: true);

    private static TopLevelKey ClassifyTopLevelKey<TText>(PdfToken key, TText source) where TText : struct, IPdfContentText {
        if (key.Equals(source, "/Type")) return TopLevelKey.Type;
        if (key.Equals(source, "/Subtype")) return TopLevelKey.Subtype;
        if (key.Equals(source, "/FT")) return TopLevelKey.FieldType;
        if (key.Equals(source, "/Encrypt")) return TopLevelKey.Encrypt;
        if (key.Equals(source, "/Parent")) return TopLevelKey.Parent;
        if (key.Equals(source, "/Kids")) return TopLevelKey.Kids;
        return TopLevelKey.Other;
    }

    private enum TopLevelKey {
        None,
        Other,
        Type,
        Subtype,
        FieldType,
        Encrypt,
        // /Parent: leaf pages, and also fields, outline items and annotations, which are built when read.
        Parent,
        // /Kids: page-tree nodes and field hierarchies.
        Kids
    }

    /// <summary>Reusable state for scanning the objects of one load.</summary>
    private sealed class DeferredObjectScan {
        private readonly List<long> _references = new();
        private readonly List<PdfToken> _keys = new();
        // Types and subtypes that whole-document passes look for across every object.
        private static readonly string[] KnownTypes = { "Page", "Pages", "Annot", "Outlines", "Filespec", "Catalog", "XRef", "ObjStm", "Sig", "StructElem" };
        private static readonly string[] KnownSubtypes = { "Widget", "Link", "FileAttachment" };
        private string? _knownType;
        private string? _knownSubtype;
        private bool _hasEncryptKey;
        private bool _mayCarrySignatureData;
        private ulong _markerNames;
        private bool _hasParentKey;
        private long _parentReference = PdfDeferredObjectSummary.NoReference;

        internal void Reset() {
            _references.Clear();
            _keys.Clear();
            _knownType = null;
            _knownSubtype = null;
            _hasEncryptKey = false;
            _mayCarrySignatureData = false;
            _markerNames = 0;
            _hasParentKey = false;
            _parentReference = PdfDeferredObjectSummary.NoReference;
        }

        internal bool IsPagesNodeType => _knownType is "Pages";

        internal bool IsPageType => _knownType is "Page";

        internal bool HasParentKey => _hasParentKey;

        internal void MarkParentKey() => _hasParentKey = true;

        internal int BeginDictionary() => _keys.Count;

        internal void MarkEncryptKey() => _hasEncryptKey = true;

        internal void EndDictionary(int keysStart) => _keys.RemoveRange(keysStart, _keys.Count - keysStart);

        // A repeated key marks the parsed dictionary incomplete, so it is not deferred.
        internal bool TryAddKey<TText>(PdfToken key, TText source, int keysStart) where TText : struct, IPdfContentText {
            if (!IsPlainName(key, source)) return false;
            if (_keys.Count - keysStart >= MaximumScannedKeysPerDictionary) return false;
            for (int index = keysStart; index < _keys.Count; index++) {
                if (SameToken(_keys[index], key, source)) return false;
            }
            _keys.Add(key);
            NoteSignatureName(key, source);
            _markerNames |= PdfDeferredMarkerNames.Find(key, source);
            return true;
        }

        internal bool TryAddName<TText>(PdfToken name, TText source, TopLevelKey topLevelKey) where TText : struct, IPdfContentText {
            if (!IsPlainName(name, source)) return false;
            NoteSignatureName(name, source);
            _markerNames |= PdfDeferredMarkerNames.Find(name, source);
            if (topLevelKey == TopLevelKey.Type) _knownType = FindKnownName(name, source, KnownTypes);
            else if (topLevelKey == TopLevelKey.Subtype) _knownSubtype = FindKnownName(name, source, KnownSubtypes);
            return true;
        }

        private static string? FindKnownName<TText>(PdfToken name, TText source, string[] candidates) where TText : struct, IPdfContentText {
            for (int index = 0; index < candidates.Length; index++) {
                string candidate = candidates[index];
                if (name.Length != candidate.Length + 1) continue;
                bool matches = true;
                for (int character = 0; character < candidate.Length && matches; character++) {
                    matches = name.GetCharacter(source, character + 1) == candidate[character];
                }
                if (matches) return candidate;
            }
            return null;
        }

        internal void AddReference(int objectNumber, int generation, TopLevelKey topLevelKey) {
            long packed = ((long)objectNumber << 32) | (uint)generation;
            _references.Add(packed);
            if (topLevelKey == TopLevelKey.Parent) _parentReference = packed;
            // Signature fields and values are found by resolving /FT and /Type, which may be indirect.
            if (topLevelKey is TopLevelKey.FieldType or TopLevelKey.Type) _mayCarrySignatureData = true;
        }

        internal PdfDeferredObjectSummary CreateSummary(int start, int length) => new(
            start,
            length,
            _references.Count == 0 ? Array.Empty<long>() : _references.ToArray(),
            _knownType,
            _knownSubtype,
            _hasEncryptKey,
            _mayCarrySignatureData,
            _markerNames,
            _parentReference);

        private void NoteSignatureName<TText>(PdfToken name, TText source) where TText : struct, IPdfContentText {
            if (name.Equals(source, "/ByteRange") || name.Equals(source, "/Sig") || name.Equals(source, "/SigFlags")) {
                _mayCarrySignatureData = true;
            }
        }

        // Without # escapes or bytes above 0x7F, a name decodes to its own characters, so tokens compare as names.
        private static bool IsPlainName<TText>(PdfToken name, TText source) where TText : struct, IPdfContentText {
            for (int index = 1; index < name.Length; index++) {
                char character = name.GetCharacter(source, index);
                if (character == '#' || character >= 0x80) return false;
            }
            return true;
        }

        private static bool SameToken<TText>(PdfToken left, PdfToken right, TText source) where TText : struct, IPdfContentText {
            if (left.Length != right.Length) return false;
            for (int index = 0; index < left.Length; index++) {
                if (left.GetCharacter(source, index) != right.GetCharacter(source, index)) return false;
            }
            return true;
        }
    }

    /// <summary>
    /// False when an object that is not built yet has no /AF or /FS key at any depth, so it cannot hold an
    /// associated-file array or a file attachment annotation.
    /// </summary>
    internal static bool MayHoldAttachmentReferences(PdfDeferredObjectSummary summary) =>
        (summary.MarkerNames & PdfDeferredMarkerNames.AttachmentKeys) != 0;

    /// <summary>
    /// The feature-marker names that whole-document probes look for, one bit each. A deferred object records which of
    /// them occur as keys or name values anywhere in its value, so a probe reads the bits instead of building the value.
    /// </summary>
    private static class PdfDeferredMarkerNames {
        // Attachment discovery looks for /AF and /FS keys in every object; /AF is already a probe marker.
        private static readonly string[] Names = PdfInspector.GetDeferredMarkerNames().Concat(new[] { "FS" }).Distinct(StringComparer.Ordinal).ToArray();
        private static readonly int[][] IndexesByLength = CreateIndexesByLength();
        // One bit per first letter, by its low five bits, turns most other names away before any comparison.
        private static readonly uint[] FirstLettersByLength = IndexesByLength
            .Select(static indexes => indexes.Aggregate(0U, static (letters, bit) => letters | 1U << (Names[bit][0] & 31))).ToArray();
        internal static readonly ulong AttachmentKeys = Bit("AF") | Bit("FS");

        internal static string GetName(int bit) => Names[bit];

        private static ulong Bit(string name) => 1UL << Array.IndexOf(Names, name);

        /// <summary>Whether every name in <paramref name="names"/> has a bit, so summaries can answer for it.</summary>
        internal static bool TracksAll(IEnumerable<string> names) {
            foreach (string name in names) {
                if (Array.IndexOf(Names, name) < 0) return false;
            }
            return true;
        }

        /// <summary>Returns the bit of a plain name token (with its leading slash), or zero when it is not tracked.</summary>
        internal static ulong Find<TText>(PdfToken name, TText source) where TText : struct, IPdfContentText {
            int length = name.Length - 1;
            if (length <= 0 || length >= FirstLettersByLength.Length ||
                (FirstLettersByLength[length] >> (name.GetCharacter(source, 1) & 31) & 1) == 0) return 0;
            int[] candidates = IndexesByLength[length];
            for (int candidateIndex = 0; candidateIndex < candidates.Length; candidateIndex++) {
                int bit = candidates[candidateIndex];
                string candidate = Names[bit];
                bool matches = true;
                for (int character = 0; character < length && matches; character++) {
                    matches = name.GetCharacter(source, character + 1) == candidate[character];
                }
                if (matches) return 1UL << bit;
            }
            return 0;
        }

        private static int[][] CreateIndexesByLength() {
            if (Names.Length > 64) throw new InvalidOperationException("Deferred marker names need one bit each.");
            int maximumLength = 0;
            foreach (string name in Names) maximumLength = Math.Max(maximumLength, name.Length);
            var buckets = new List<int>[maximumLength + 1];
            for (int bit = 0; bit < Names.Length; bit++) (buckets[Names[bit].Length] ??= new List<int>()).Add(bit);
            var result = new int[maximumLength + 1][];
            for (int length = 0; length < result.Length; length++) result[length] = buckets[length]?.ToArray() ?? Array.Empty<int>();
            return result;
        }
    }
}
