namespace OfficeIMO.Email.Store;

/// <summary>
/// Position in the results of one query over one store. <see cref="Value"/> can be saved and used by another process,
/// as long as the store and the query are unchanged.
/// </summary>
public sealed class EmailStoreSearchCheckpoint : IEquatable<EmailStoreSearchCheckpoint> {
    private const int Magic = 0x5353494F;
    private const byte Version = 1;
    // Written by OfficeIMO.Email.Store before 4.1, one for sorted pages and one for text search.
    private const int LegacyPageMagic = 0x314D494F;
    private const int LegacyContentMagic = 0x4353494F;
    private const int MaxEncodedLength = 128 * 1024;
    private readonly IReadOnlyList<byte[]> _sortValues;

    private EmailStoreSearchCheckpoint(string value, long itemOffset, string sourceFingerprint, string querySignature,
        IReadOnlyList<byte[]> sortValues) {
        Value = value;
        ItemOffset = itemOffset;
        SourceFingerprint = sourceFingerprint;
        QuerySignature = querySignature;
        _sortValues = sortValues;
    }

    /// <summary>Base64 text that is safe in a URL or file name.</summary>
    public string Value { get; }

    /// <summary>Items already read in store order. Zero for a sorted query, which continues after a match instead.</summary>
    public long ItemOffset { get; }

    /// <summary>SHA-256 fingerprint of the store that the position belongs to.</summary>
    public string SourceFingerprint { get; }

    internal string QuerySignature { get; }

    /// <summary>Reads a saved checkpoint.</summary>
    /// <exception cref="InvalidDataException">The text is not a checkpoint, or an earlier major or minor version saved it.</exception>
    public static EmailStoreSearchCheckpoint Parse(string value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(value);
        if (value.Length > MaxEncodedLength) throw new InvalidDataException("The search checkpoint is too large.");
        byte[] bytes;
        try {
            string normalized = value.Replace('-', '+').Replace('_', '/');
            if (normalized.Length % 4 == 2) normalized += "==";
            else if (normalized.Length % 4 == 3) normalized += "=";
            bytes = Convert.FromBase64String(normalized);
        } catch (FormatException exception) {
            throw new InvalidDataException("The search checkpoint is not valid Base64.", exception);
        }
        try {
            return Read(value, bytes);
        } catch (EndOfStreamException exception) {
            throw new InvalidDataException("The search checkpoint is incomplete.", exception);
        }
    }

    /// <summary>Reads a saved checkpoint, or returns false when <see cref="Parse"/> would throw.</summary>
    public static bool TryParse(string? value, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out EmailStoreSearchCheckpoint? checkpoint) {
        try {
            checkpoint = value == null ? null : Parse(value);
            return checkpoint != null;
        } catch (Exception exception) when (exception is ArgumentException || exception is InvalidDataException) {
            checkpoint = null;
            return false;
        }
    }

    private static EmailStoreSearchCheckpoint Read(string value, byte[] bytes) {
        using var stream = new MemoryStream(bytes, writable: false);
        using var reader = new BinaryReader(stream, Encoding.UTF8, leaveOpen: true);
        int magic = reader.ReadInt32();
        if (magic == LegacyPageMagic || magic == LegacyContentMagic) {
            throw new InvalidDataException(
                "The search checkpoint was saved by a version before 4.1, which this version cannot continue. Start the search again without it.");
        }
        if (magic != Magic || reader.ReadByte() != Version) {
            throw new InvalidDataException("The search checkpoint format or version is unsupported.");
        }
        long offset = reader.ReadInt64();
        string source = EmailStoreScalarCodec.ReadString(reader, 256);
        string query = EmailStoreScalarCodec.ReadString(reader, 256);
        int count = reader.ReadInt32();
        if (offset < 0 || offset > int.MaxValue || source.Length != 64 || query.Length != 64 || count < 0 || count > 64 ||
            count > 0 && offset != 0) {
            throw new InvalidDataException("The search checkpoint is invalid.");
        }
        var values = new byte[count][];
        for (int index = 0; index < count; index++) {
            int length = reader.ReadInt32();
            if (length <= 0 || length > 65_536 || length > stream.Length - stream.Position) {
                throw new InvalidDataException("The search checkpoint is invalid.");
            }
            values[index] = reader.ReadBytes(length);
        }
        if (stream.Position != stream.Length) throw new InvalidDataException("The search checkpoint contains trailing data.");
        return new EmailStoreSearchCheckpoint(value, offset, source, query, values);
    }

    internal static EmailStoreSearchCheckpoint AfterItem(EmailStoreSearchPlan plan, long itemOffset, string sourceFingerprint) {
        ArgumentOutOfRangeException.ThrowIfNegative(itemOffset);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(itemOffset, int.MaxValue);
        return Create(plan, itemOffset, sourceFingerprint, Array.Empty<byte[]>());
    }

    internal static EmailStoreSearchCheckpoint AfterMatch(EmailStoreSearchPlan plan, EmailStoreQueryRow row, string sourceFingerprint) =>
        Create(plan, 0, sourceFingerprint,
            plan.Sort.Select(sort => EmailStoreScalarCodec.Serialize(sort.Field.Read(row))).ToArray());

    private static EmailStoreSearchCheckpoint Create(EmailStoreSearchPlan plan, long itemOffset, string sourceFingerprint,
        IReadOnlyList<byte[]> sortValues) {
        using var stream = new MemoryStream();
        using (var writer = new BinaryWriter(stream, Encoding.UTF8, leaveOpen: true)) {
            writer.Write(Magic);
            writer.Write(Version);
            writer.Write(itemOffset);
            EmailStoreScalarCodec.WriteString(writer, sourceFingerprint);
            EmailStoreScalarCodec.WriteString(writer, plan.Signature);
            writer.Write(sortValues.Count);
            foreach (byte[] sortValue in sortValues) {
                writer.Write(sortValue.Length);
                writer.Write(sortValue);
            }
        }
        string value = Convert.ToBase64String(stream.ToArray()).TrimEnd('=').Replace('+', '-').Replace('/', '_');
        return new EmailStoreSearchCheckpoint(value, itemOffset, sourceFingerprint, plan.Signature, sortValues);
    }

    internal void Validate(EmailStoreSearchPlan plan, string sourceFingerprint) {
        if (!StringComparer.Ordinal.Equals(SourceFingerprint, sourceFingerprint)) {
            throw new ArgumentException("The search checkpoint belongs to a changed or different store.");
        }
        if (!StringComparer.Ordinal.Equals(QuerySignature, plan.Signature)) {
            throw new ArgumentException("The search checkpoint belongs to a different query.");
        }
    }

    internal IReadOnlyList<object?> DecodeSortValues(EmailStoreSearchPlan plan) {
        if (_sortValues.Count != plan.Sort.Count) throw new InvalidDataException("The search checkpoint does not contain the expected sort values.");
        return _sortValues.Select((value, index) => EmailStoreScalarCodec.Deserialize(value, plan.Sort[index].Field.ValueType)).ToArray();
    }

    /// <inheritdoc />
    public bool Equals(EmailStoreSearchCheckpoint? other) => other != null && StringComparer.Ordinal.Equals(Value, other.Value);

    /// <inheritdoc />
    public override bool Equals(object? obj) => Equals(obj as EmailStoreSearchCheckpoint);

    /// <inheritdoc />
    public override int GetHashCode() => StringComparer.Ordinal.GetHashCode(Value);

    /// <inheritdoc />
    public override string ToString() => Value;
}
