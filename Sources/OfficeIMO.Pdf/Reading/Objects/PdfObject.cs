using System.Runtime.InteropServices;

namespace OfficeIMO.Pdf;

internal abstract class PdfObject {
    // Retain lenient read compatibility while exposing discarded or incomplete syntax
    // to mutation preflight and conservative feature detection.
    internal bool HasIncompleteSyntax { get; set; }
}

/// <summary>PDF numeric value (integer or real).</summary>
internal sealed class PdfNumber : PdfObject {
    public double Value { get; }
    public PdfNumber(double value) { Value = value; }
    public override string ToString() => Value.ToString(System.Globalization.CultureInfo.InvariantCulture);
}

/// <summary>PDF boolean value.</summary>
internal sealed class PdfBoolean : PdfObject {
    public bool Value { get; }
    public PdfBoolean(bool value) { Value = value; }
    public override string ToString() => Value ? "true" : "false";
}

/// <summary>PDF name object (e.g. /Type, /Font).</summary>
internal sealed class PdfName : PdfObject {
    public string Name { get; }
    public PdfName(string name) { Name = name; }
    public override string ToString() => "/" + Name;
}

/// <summary>PDF literal string object (..).</summary>
internal sealed class PdfStringObj : PdfObject {
    public string Value { get; }
    public bool UseTextStringEncoding { get; }
    public byte[] RawBytes { get; }
    /// <summary>Byte-constructed and parsed strings retain their payload without re-encoding the decoded view.</summary>
    internal bool PreserveRawBytes { get; }
    internal int? EncodedTokenLength { get; }
    internal int? EncodedTokenOffset { get; }
    /// <summary>The address this string holds. URI actions keep plain bytes, which producers write as UTF-8 beyond ASCII, without a mark.</summary>
    internal string UriValue => _uriValue ??= PdfTextString.IsUnmarkedUtf8(RawBytes) ? System.Text.Encoding.UTF8.GetString(RawBytes) : Value;
    // Many links can share one address.
    private string? _uriValue;

    public PdfStringObj(string value, bool useTextStringEncoding = false) {
        Value = value;
        UseTextStringEncoding = useTextStringEncoding;
        RawBytes = useTextStringEncoding
            ? PdfTextString.Encode(value)
            : PdfEncoding.Latin1GetBytes(value);
    }

    public PdfStringObj(
        byte[] rawBytes,
        bool useTextStringEncoding = false,
        int? encodedTokenLength = null) {
        RawBytes = (byte[])rawBytes.Clone();
        PreserveRawBytes = true;
        Value = PdfTextString.Decode(rawBytes);
        UseTextStringEncoding = useTextStringEncoding;
        EncodedTokenLength = encodedTokenLength;
    }

    /// <summary>Adopts bytes allocated exclusively for a parsed string token.</summary>
    internal static PdfStringObj FromParsedBytes(
        byte[] ownedRawBytes,
        string decodedValue,
        bool useTextStringEncoding,
        int? encodedTokenLength,
        int? encodedTokenOffset = null) => new PdfStringObj(
            ownedRawBytes,
            decodedValue,
            useTextStringEncoding,
            encodedTokenLength,
            encodedTokenOffset);

    private PdfStringObj(
        byte[] ownedRawBytes,
        string decodedValue,
        bool useTextStringEncoding,
        int? encodedTokenLength,
        int? encodedTokenOffset) {
        RawBytes = ownedRawBytes;
        PreserveRawBytes = true;
        Value = decodedValue;
        UseTextStringEncoding = useTextStringEncoding;
        EncodedTokenLength = encodedTokenLength;
        EncodedTokenOffset = encodedTokenOffset;
    }

    public override string ToString() => Value;
}

/// <summary>PDF array object.</summary>
internal sealed class PdfArray : PdfObject {
    public PdfArray() { }
    internal PdfArray(int capacity) {
        if (capacity > 0) Items.Capacity = capacity;
    }

    public System.Collections.Generic.List<PdfObject> Items { get; } = new();
}

/// <summary>PDF null object.</summary>
internal sealed class PdfNull : PdfObject {
    private PdfNull() { }
    public static PdfNull Instance { get; } = new PdfNull();
    public override string ToString() => "null";
}

/// <summary>PDF dictionary object.</summary>
internal sealed class PdfDictionary : PdfObject {
    public PdfDictionary() => Items = new();
    internal PdfDictionary(int capacity) => Items = new(capacity > 0 ? capacity : 0);

    public System.Collections.Generic.Dictionary<string, PdfObject> Items { get; }
    public T? Get<T>(string key) where T : PdfObject => Items.TryGetValue(key, out var v) ? v as T : null;
}

/// <summary>PDF indirect reference (e.g. 5 0 R).</summary>
internal sealed class PdfReference : PdfObject {
    public int ObjectNumber { get; }
    public int Generation { get; }
    public PdfReference(int obj, int gen) { ObjectNumber = obj; Generation = gen; }
    public override string ToString() => $"{ObjectNumber} {Generation} R";
}

/// <summary>PDF stream object (dictionary + bytes).</summary>
internal sealed class PdfStream : PdfObject {
    private byte[]? _data;
    private readonly ReadOnlyMemory<byte> _source;
    private readonly PdfSeekableInput? _seekableSource;
    private readonly int _seekableOffset;
    private readonly int _seekableLength;

    public PdfDictionary Dictionary { get; }
    public byte[] Data => GetData(CancellationToken.None);

    internal byte[] GetData(CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[]? data = Volatile.Read(ref _data);
        if (data is not null) return data;
        if (_seekableSource is not null)
            return Materialize(_seekableSource.ReadAt(_seekableOffset, _seekableLength, cancellationToken));
        if (!cancellationToken.CanBeCanceled) return Materialize(_source.ToArray());
        data = new byte[_source.Length];
        CopyData(_source.Span, data, cancellationToken);
        return Materialize(data);
    }

    private byte[] Materialize(byte[] data) => Interlocked.CompareExchange(ref _data, data, null) ?? data;

    internal int DataLength => _data?.Length ?? (_seekableSource is null ? _source.Length : _seekableLength);
    internal long DataLongLength => DataLength;
    /// <summary>True for a glyph description of a Type 3 font.</summary>
    internal bool IsType3Glyph { get; set; }

    /// <summary>True when a decode filter failed; <see cref="Data"/> contains original undecoded bytes.</summary>
    public bool DecodingFailed { get; }
    /// <summary>Error message from decode failure, when available.</summary>
    public string? DecodingError { get; }
    public PdfStream(PdfDictionary dict, byte[] data, bool decodingFailed = false, string? error = null) {
        Dictionary = dict;
        _data = data;
        DecodingFailed = decodingFailed;
        DecodingError = error;
    }

    private PdfStream(PdfDictionary dictionary, ReadOnlyMemory<byte> source, bool decodingFailed, string? error) {
        Dictionary = dictionary;
        _source = source;
        DecodingFailed = decodingFailed;
        DecodingError = error;
    }

    internal PdfStream(PdfDictionary dictionary, PdfSeekableInput source, int sourceOffset, int sourceLength,
        bool decodingFailed, string? error) {
        source.ValidateRange(sourceOffset, sourceLength);
        Dictionary = dictionary;
        _seekableSource = source;
        _seekableOffset = sourceOffset;
        _seekableLength = sourceLength;
        DecodingFailed = decodingFailed;
        DecodingError = error;
    }

    private PdfStream(PdfStream source, PdfDictionary dictionary) {
        Dictionary = dictionary;
        HasIncompleteSyntax = source.HasIncompleteSyntax;
        DecodingFailed = source.DecodingFailed;
        DecodingError = source.DecodingError;
        _source = source._source;
        _seekableSource = source._seekableSource;
        _seekableOffset = source._seekableOffset;
        _seekableLength = source._seekableLength;
        _data = Volatile.Read(ref source._data);
    }

    /// <summary>The same stream bytes behind another dictionary.</summary>
    internal PdfStream WithDictionary(PdfDictionary dictionary) => new(this, dictionary);

    internal static PdfStream FromOwnedSource(
        PdfDictionary dictionary,
        ReadOnlyMemory<byte> source,
        int sourceOffset,
        int sourceLength,
        bool decodingFailed = false,
        string? error = null) {
        if (sourceOffset < 0 || sourceLength < 0 || sourceOffset > source.Length - sourceLength) {
            throw new ArgumentOutOfRangeException(nameof(sourceLength));
        }
        return new PdfStream(dictionary, source.Slice(sourceOffset, sourceLength), decodingFailed, error);
    }

    internal void CopyDataTo(byte[] destination, int destinationOffset) =>
        CopyDataTo(destination, destinationOffset, CancellationToken.None);

    internal void CopyDataTo(byte[] destination, int destinationOffset, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_seekableSource is not null && Volatile.Read(ref _data) is null) {
            _seekableSource.ReadAt(_seekableOffset, destination, destinationOffset, _seekableLength, cancellationToken);
            return;
        }
        CopyData(GetDataMemory(cancellationToken).Span, destination.AsSpan(destinationOffset), cancellationToken);
    }

    private static void CopyData(ReadOnlySpan<byte> source, Span<byte> destination, CancellationToken cancellationToken) {
        for (int offset = 0; offset < source.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = Math.Min(65536, source.Length - offset);
            source.Slice(offset, count).CopyTo(destination.Slice(offset));
            offset += count;
        }
        cancellationToken.ThrowIfCancellationRequested();
    }

    private ReadOnlyMemory<byte> GetDataMemory(CancellationToken cancellationToken) =>
        _seekableSource is not null
            ? GetData(cancellationToken)
            : Volatile.Read(ref _data) is { } data ? data : _source;

    internal void GetDataSegment(out byte[] buffer, out int offset, out int length, CancellationToken cancellationToken = default) {
        if (MemoryMarshal.TryGetArray(GetDataMemory(cancellationToken), out ArraySegment<byte> segment)) {
            buffer = segment.Array!;
            offset = segment.Offset;
            length = segment.Count;
            return;
        }

        buffer = GetData(cancellationToken);
        offset = 0;
        length = buffer.Length;
    }
}

/// <summary>PDF indirect object wrapper.</summary>
internal sealed class PdfIndirectObject : PdfObject {
    /// <summary>Byte offset of the selected definition, or its containing object stream, in the input PDF.</summary>
    internal int SourceOffset { get; set; } = -1;
    /// <summary>Chronological update containing this definition, derived from the active xref chain.</summary>
    internal int SourceRevision { get; set; } = -1;
    public int ObjectNumber { get; }
    public int Generation { get; }

    private PdfObject? _value;
    // Holds the source of a value that has been validated but not built yet. Cleared once the value exists.
    private PdfDeferredObjectSource? _deferred;
    private readonly PdfDeferredObjectSummary? _summary;
    private readonly PdfIndirectObject? _source;
    private readonly List<PdfIndirectObject>? _copied;

    /// <summary>The object's value. A deferred object is parsed on first access, once, and the same instance is returned afterwards.</summary>
    public PdfObject Value => Volatile.Read(ref _value) ?? Materialize();

    public PdfIndirectObject(int number, int generation, PdfObject value) { ObjectNumber = number; Generation = generation; _value = value; }

    /// <summary>Creates an object whose value is parsed from <paramref name="source"/> when first read.</summary>
    internal PdfIndirectObject(int number, int generation, PdfDeferredObjectSource source, PdfDeferredObjectSummary summary) {
        ObjectNumber = number;
        Generation = generation;
        _deferred = source;
        _summary = summary;
    }

    private PdfIndirectObject(PdfIndirectObject source, List<PdfIndirectObject>? copied) {
        ObjectNumber = source.ObjectNumber;
        Generation = source.Generation;
        SourceOffset = source.SourceOffset;
        SourceRevision = source.SourceRevision;
        _source = source;
        _copied = copied;
        _summary = source._summary;
    }

    /// <summary>
    /// Returns an object whose value can be edited without changing this one. The value is copied when it is first read
    /// through <see cref="Value"/>; <see cref="ReadOnlyValue"/> reads it without a copy. A fork adds itself to
    /// <paramref name="copied"/> when its value is copied, so <see cref="DiscardCopy"/> can make it reusable.
    /// </summary>
    internal PdfIndirectObject Fork(List<PdfIndirectObject>? copied = null) =>
        new(_source is not null && Volatile.Read(ref _value) is null ? _source : this, copied);

    /// <summary>Drops a fork's edited value, so it reads as the object it was forked from again.</summary>
    internal void DiscardCopy() {
        if (_source is not null) Volatile.Write(ref _value, null);
    }

    /// <summary>True for an object made by <see cref="Fork"/>.</summary>
    internal bool IsFork => _source is not null;

    /// <summary>
    /// The value for callers that only look at it. Until a fork is read through <see cref="Value"/> this is the instance
    /// of the object it was forked from, so it must not be edited or compared by identity.
    /// </summary>
    internal PdfObject ReadOnlyValue => Volatile.Read(ref _value) ?? (_source is null ? Materialize() : _source.ReadOnlyValue);

    /// <summary>
    /// The value for a caller that reads it once. A value that is not built yet is parsed for this call and not kept,
    /// so a pass over many objects does not leave all of them in memory.
    /// </summary>
    internal PdfObject ReadOnce() {
        if (Volatile.Read(ref _value) is { } value) return value;
        if (_source is not null) return _source.ReadOnce();
        return Volatile.Read(ref _deferred) is { } deferred
            ? deferred.Parse(_summary!.Start, _summary.Length)
            : Volatile.Read(ref _value)!;
    }

    /// <summary>
    /// Returns the load-time summary of a value that has not been built yet. Whole-document passes use it
    /// in place of <see cref="Value"/> so they do not parse objects nobody reads.
    /// </summary>
    internal bool TryGetUnbuiltSummary(out PdfDeferredObjectSummary summary) {
        summary = _summary!;
        return _summary is not null && Volatile.Read(ref _value) is null;
    }

    /// <summary>Reads direct structure metadata from an unbuilt dictionary, when available.</summary>
    internal PdfSimpleStructureElement? ReadSimpleStructureElement(CancellationToken cancellationToken) {
        PdfDeferredObjectSource? source = Volatile.Read(ref _deferred);
        return source is not null && _summary is { } summary && Volatile.Read(ref _value) is null
            ? source.ReadSimpleStructureElement(summary, cancellationToken)
            : null;
    }

    /// <summary>True when <see cref="Value"/> is already built, so reading it cannot parse anything.</summary>
    internal bool IsValueBuilt => Volatile.Read(ref _value) is not null;

    private PdfObject Materialize() {
        // Parsing is a pure function of the retained bytes, so racing readers may each parse, but only the first
        // published value is kept and every caller returns it. No lock is taken: these objects also live in
        // identity-hashed sets, and locking an object whose header holds a hash code inflates a sync block.
        if (_source is not null) {
            PdfObject copy = CopyForEditing(_source.ReadOnlyValue);
            if (Interlocked.CompareExchange(ref _value, copy, null) is { } existing) return existing;
            _copied?.Add(this);
            return copy;
        }
        PdfDeferredObjectSource? deferred = Volatile.Read(ref _deferred);
        if (deferred is null) return Volatile.Read(ref _value)!;
        PdfObject parsed = deferred.Parse(_summary!.Start, _summary.Length);
        PdfObject value = Interlocked.CompareExchange(ref _value, parsed, null) ?? parsed;
        Volatile.Write(ref _deferred, null);
        return value;
    }

    // Only containers are editable; scalars and stream bytes are shared. The parser bounds the nesting depth.
    private static PdfObject CopyForEditing(PdfObject value) {
        switch (value) {
            case PdfDictionary dictionary:
                return CopyDictionary(dictionary);
            case PdfArray array:
                var items = new PdfArray(array.Items.Count) { HasIncompleteSyntax = array.HasIncompleteSyntax };
                foreach (PdfObject item in array.Items) items.Items.Add(CopyForEditing(item));
                return items;
            case PdfStream stream:
                return stream.WithDictionary(CopyDictionary(stream.Dictionary));
            default:
                return value;
        }
    }

    private static PdfDictionary CopyDictionary(PdfDictionary dictionary) {
        var copy = new PdfDictionary(dictionary.Items.Count) { HasIncompleteSyntax = dictionary.HasIncompleteSyntax };
        foreach (KeyValuePair<string, PdfObject> entry in dictionary.Items) copy.Items.Add(entry.Key, CopyForEditing(entry.Value));
        return copy;
    }
}

/// <summary>
/// Decoded bytes of an object stream whose objects were validated at load and are parsed only when their values are read.
/// One instance is shared by all deferred objects of the stream.
/// </summary>
internal sealed class PdfDeferredObjectSource {
    private readonly PdfByteContentText _text;
    private readonly PdfReadLimits _limits;
    private readonly bool _classicDictionaries;

    internal PdfDeferredObjectSource(byte[] data, PdfReadLimits limits)
        : this(new PdfByteContentText(data), limits, classicDictionaries: false) {
    }

    private PdfDeferredObjectSource(PdfByteContentText text, PdfReadLimits limits, bool classicDictionaries) {
        _text = text;
        _limits = limits;
        _classicDictionaries = classicDictionaries;
    }

    /// <summary>
    /// Dictionaries of top-level indirect objects in a stable input buffer. Their summaries span the text between
    /// the outer delimiters, which is what the eager load parses for such an object.
    /// </summary>
    internal static PdfDeferredObjectSource ForClassicDictionaries(PdfByteContentText text, PdfReadLimits limits) =>
        new(text, limits, classicDictionaries: true);

    internal bool Holds(byte[] data) => ReferenceEquals(_text.Source, data);

    internal PdfSimpleStructureElement? ReadSimpleStructureElement(PdfDeferredObjectSummary summary, CancellationToken cancellationToken) {
        // Only a classic summary starts after the opening delimiter.
        int start = summary.Start;
        int length = summary.Length;
        if (!_classicDictionaries) {
            if (length < 4 || _text[start] != '<' || _text[start + 1] != '<') return null;
            start += 2;
            length -= 2;
        }
        return PdfSyntax.ReadSimpleStructureElement(_text, start, length, summary.References, _limits, cancellationToken);
    }

    // The load-time scan accepted these bytes under the same limits, so this parse cannot fail or exceed them.
    internal PdfObject Parse(int start, int length) => _classicDictionaries
        ? PdfSyntax.ParseDeferredClassicDictionary(_text, start, length, _limits)
        : PdfSyntax.ParseDeferredObject(_text, start, length, _limits);
}

/// <summary>
/// What load-time passes need from an object that has not been built: its outgoing references and a few
/// top-level facts. It is recorded only for objects whose syntax is complete and unambiguous.
/// </summary>
internal sealed class PdfDeferredObjectSummary {
    /// <summary>Marks <see cref="ParentReference"/> when the value has no top-level /Parent given by reference.</summary>
    internal const long NoReference = -1;

    internal PdfDeferredObjectSummary(int start, int length, long[] references, string? knownType, string? knownSubtype, bool hasEncryptKey, bool mayCarrySignatureData, ulong markerNames, long parentReference = NoReference) {
        ParentReference = parentReference;
        Start = start;
        Length = length;
        References = references;
        KnownType = knownType;
        KnownSubtype = knownSubtype;
        HasEncryptKey = hasEncryptKey;
        MayCarrySignatureData = mayCarrySignatureData;
        MarkerNames = markerNames;
    }

    /// <summary>
    /// One bit for each whole-document feature-marker name that occurs as a key or name value at any depth of the value.
    /// </summary>
    internal ulong MarkerNames { get; }

    /// <summary>
    /// The top-level /Parent when it is a reference, as object number (high 32 bits) and generation (low 32 bits);
    /// otherwise <see cref="NoReference"/>. The page-tree walk checks a leaf page's parent link with it.
    /// </summary>
    internal long ParentReference { get; }

    /// <summary>Offset of the object in its source's decoded bytes.</summary>
    internal int Start { get; }

    /// <summary>Length of the object in its source's decoded bytes.</summary>
    internal int Length { get; }

    /// <summary>Every reference in the value at any depth, as object number (high 32 bits) and generation (low 32 bits).</summary>
    internal long[] References { get; }

    /// <summary>
    /// The direct top-level /Type name when it is one that whole-document passes look for, such as Catalog, XRef, Page or StructElem.
    /// Null for any other type, or when /Type is absent or not a direct name.
    /// </summary>
    internal string? KnownType { get; }

    /// <summary>The direct top-level /Subtype name when it is Widget, Link or FileAttachment; otherwise null.</summary>
    internal string? KnownSubtype { get; }

    /// <summary>The value is a dictionary with a top-level /Encrypt key.</summary>
    internal bool HasEncryptKey { get; }

    /// <summary>
    /// The value holds a /ByteRange, /Sig or /SigFlags name at any depth, or a top-level /FT or /Type given by reference.
    /// Objects without these cannot be signature fields, signature values or signature markers.
    /// </summary>
    internal bool MayCarrySignatureData { get; }
}

internal static class PdfObjectLookup {
    public static bool TryGet(
        System.Collections.Generic.Dictionary<int, PdfIndirectObject> objects,
        PdfReference reference,
        out PdfIndirectObject indirect) {
        if (objects.TryGetValue(reference.ObjectNumber, out indirect!) &&
            indirect.Generation == reference.Generation) {
            return true;
        }

        indirect = null!;
        return false;
    }

    public static PdfObject? Resolve(
        System.Collections.Generic.Dictionary<int, PdfIndirectObject> objects,
        PdfObject? value) {
        if (value is PdfReference reference &&
            TryGet(objects, reference, out var indirect)) {
            return indirect.Value;
        }

        return value;
    }

    /// <summary>Resolves like <see cref="Resolve"/> without copying a forked object; see <see cref="PdfIndirectObject.ReadOnlyValue"/>.</summary>
    public static PdfObject? ResolveReadOnly(
        System.Collections.Generic.Dictionary<int, PdfIndirectObject> objects,
        PdfObject? value) =>
        value is PdfReference reference && TryGet(objects, reference, out var indirect) ? indirect.ReadOnlyValue : value;

    public static PdfObject? ResolveChain(
        System.Collections.Generic.Dictionary<int, PdfIndirectObject> objects,
        PdfObject? value) => ResolveChainCancellable(objects, value, default);

    public static PdfObject? ResolveChainCancellable(
        System.Collections.Generic.Dictionary<int, PdfIndirectObject> objects,
        PdfObject? value,
        System.Threading.CancellationToken cancellationToken) =>
        TryResolveReferenceChainCancellable(objects, value, out PdfObject? resolved, cancellationToken) ? resolved : null;

    public static bool TryResolveReferenceChain(
        System.Collections.Generic.Dictionary<int, PdfIndirectObject> objects,
        PdfObject? value,
        out PdfObject? resolved) => TryResolveReferenceChainCancellable(objects, value, out resolved, default);

    public static bool TryResolveReferenceChainCancellable(
        System.Collections.Generic.Dictionary<int, PdfIndirectObject> objects,
        PdfObject? value,
        out PdfObject? resolved,
        System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var visited = new System.Collections.Generic.HashSet<(int ObjectNumber, int Generation)>();
        resolved = value;
        while (resolved is PdfReference reference) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!visited.Add((reference.ObjectNumber, reference.Generation)) ||
                !TryGet(objects, reference, out PdfIndirectObject indirect)) {
                resolved = null;
                return false;
            }
            resolved = indirect.Value;
        }
        return true;
    }
}
