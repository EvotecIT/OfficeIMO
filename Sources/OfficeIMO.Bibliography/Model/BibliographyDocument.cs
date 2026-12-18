using OfficeIMO.Core.Internal;
using System.Security.Cryptography;

namespace OfficeIMO.Bibliography;

/// <summary>An editable, format-neutral, source-backed bibliography.</summary>
public sealed partial class BibliographyDocument : IDisposable {
    /// <summary>Releases the document. Its in-memory model holds no open files or streams.</summary>
    public void Dispose() { }

    private readonly string? _originalText;
    private readonly byte[]? _originalBytes;
    private readonly string _baselineFingerprint;

    /// <summary>Creates an empty bibliography for the destination format on the options, BibTeX by default.</summary>
    public static BibliographyDocument Create(BibliographyCreateOptions? options = null) =>
        new BibliographyDocument(options?.Format ?? BibliographyFormat.BibTex);

    private BibliographyDocument(BibliographyFormat format) {
        ValidateFormat(format);
        SourceFormat = format;
        _baselineFingerprint = BibliographyFingerprint.Create(this);
    }

    internal BibliographyDocument(BibliographyFormat format, IList<BibliographyItem> items, IList<BibliographyNativeEntry> nativeEntries, string originalText, byte[]? originalBytes, IReadOnlyList<BibliographyDiagnostic> diagnostics, bool cslJsonSingleObjectRoot = false, bool endNoteRecordsRoot = false, string? endNoteRootElementName = null, string? endNoteRecordsElementName = null, CancellationToken cancellationToken = default) {
        ValidateFormat(format);
        SourceFormat = format;
        _items.AddRange(items ?? throw new ArgumentNullException(nameof(items)));
        _nativeEntries.AddRange(nativeEntries ?? throw new ArgumentNullException(nameof(nativeEntries)));
        _originalText = originalText ?? throw new ArgumentNullException(nameof(originalText));
        _originalBytes = originalBytes;
        Diagnostics = diagnostics ?? Array.Empty<BibliographyDiagnostic>();
        CslJsonSingleObjectRoot = cslJsonSingleObjectRoot;
        EndNoteRecordsRoot = endNoteRecordsRoot;
        EndNoteRootElementName = endNoteRootElementName;
        EndNoteRecordsElementName = endNoteRecordsElementName;
        _baselineFingerprint = BibliographyFingerprint.Create(this, cancellationToken);
    }

    /// <summary>Source format, or intended format for a new document.</summary>
    public BibliographyFormat SourceFormat { get; }
    private readonly List<BibliographyItem> _items = new List<BibliographyItem>();
    private readonly List<BibliographyNativeEntry> _nativeEntries = new List<BibliographyNativeEntry>();

    /// <summary>Editable citation records in source order.</summary>
    public IReadOnlyList<BibliographyItem> Items => _items;
    /// <summary>Parser and recovery diagnostics.</summary>
    public IReadOnlyList<BibliographyDiagnostic> Diagnostics { get; private set; } = Array.Empty<BibliographyDiagnostic>();
    /// <summary>Document-level native directives retained in source order.</summary>
    public IReadOnlyList<BibliographyNativeEntry> NativeEntries => _nativeEntries;

    internal List<BibliographyItem> ItemList => _items;
    internal List<BibliographyNativeEntry> NativeEntryList => _nativeEntries;

    /// <summary>Adds a citation record at the end, or at <paramref name="index"/>.</summary>
    /// <param name="item">The record to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added record.</returns>
    public BibliographyItem AddItem(BibliographyItem item, int? index = null) => BibliographyChildList.Add(_items, item, index, nameof(item));
    /// <summary>Removes a citation record.</summary>
    /// <returns>True when the record was found and removed.</returns>
    public bool RemoveItem(BibliographyItem item) => BibliographyChildList.Remove(_items, item, nameof(item));

    /// <summary>Adds a document-level native directive at the end, or at <paramref name="index"/>.</summary>
    /// <param name="entry">The directive to add.</param>
    /// <param name="index">Zero-based position, or null to append.</param>
    /// <returns>The added directive.</returns>
    public BibliographyNativeEntry AddNativeEntry(BibliographyNativeEntry entry, int? index = null) => BibliographyChildList.Add(_nativeEntries, entry, index, nameof(entry));
    /// <summary>Removes a document-level native directive.</summary>
    /// <returns>True when the directive was found and removed.</returns>
    public bool RemoveNativeEntry(BibliographyNativeEntry entry) => BibliographyChildList.Remove(_nativeEntries, entry, nameof(entry));
    /// <summary>True when the semantic model differs from the parsed baseline.</summary>
    public bool IsModified => !string.Equals(_baselineFingerprint, BibliographyFingerprint.Create(this), StringComparison.Ordinal);
    /// <summary>True when exact original text is available.</summary>
    public bool HasOriginalSource => _originalText != null;

    /// <summary>Original decoded source text, when the document was parsed or loaded.</summary>
    public string? OriginalSourceText => _originalText;

    /// <summary>Returns a copy of the original loaded bytes, or null when the document was parsed from text or created in memory.</summary>
    public byte[]? GetOriginalBytes() => _originalBytes == null ? null : (byte[])_originalBytes.Clone();

    internal string? OriginalText => _originalText;
    internal byte[]? OriginalBytes => _originalBytes;
    internal bool CslJsonSingleObjectRoot { get; }
    internal bool EndNoteRecordsRoot { get; }
    internal string? EndNoteRootElementName { get; }
    internal string? EndNoteRecordsElementName { get; }
    internal bool IsModifiedWithCancellation(CancellationToken cancellationToken) => !string.Equals(_baselineFingerprint, BibliographyFingerprint.Create(this, cancellationToken), StringComparison.Ordinal);

    /// <summary>Parses bibliography text in <see cref="BibliographyLoadOptions.Format"/>, or the format detected from the content.</summary>
    /// <param name="text">Bibliography text.</param>
    /// <param name="options">Format, parser limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels parsing.</param>
    public static BibliographyDocument Parse(string text, BibliographyLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(text);
            BibliographyFormat format = options?.Format ?? BibliographyFormatDetector.Detect(text, options, cancellationToken);
            return BibliographyReader.Parse(text, format, options, null, cancellationToken);
        }, (document, elapsed) => CreateReadReport(document, "Bibliography", elapsed), static _ => { });

    /// <summary>True when the parser reported an error diagnostic and recovered.</summary>
    public bool HasErrors => Diagnostics.Any(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);

    internal static OfficeConversionReport CreateReadReport(BibliographyDocument document, string source, TimeSpan elapsed) =>
        new OfficeConversionReport(source, document.SourceFormat.ToString(), itemsWritten: document.Items.Count, elapsed: elapsed,
            diagnostics: document.Diagnostics.Select(static diagnostic => new OfficeDiagnostic(diagnostic.Code,
                diagnostic.Severity switch {
                    OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                    OfficeDiagnosticSeverity.Warning => OfficeDiagnosticSeverity.Warning,
                    _ => OfficeDiagnosticSeverity.Information
                }, diagnostic.Message, format: "Bibliography")));

    // Writes or converts the document, keeping the text, bytes and report together.
    internal BibliographyWriteResult Write(BibliographySaveOptions? options = null, CancellationToken cancellationToken = default) =>
        BibliographyWriter.Write(this, options, cancellationToken);

    /// <summary>Writes or converts the document to bytes.</summary>
    public byte[] ToBytes(BibliographySaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        return Write(options, cancellationToken).Bytes;
    }

    /// <summary>Writes or converts the document to text in the format the options select.</summary>
    /// <param name="options">Format, writer mode and output settings, or null to preserve the source format.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    public string ToText(BibliographySaveOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            BibliographyWriteResult written = Write(options, cancellationToken);
            report = written.Report;
            return written.Content;
        });

    /// <summary>Writes text in preserve mode using the source format; see <see cref="ToText"/>.</summary>
    public override string ToString() => Write().Content;

    private static void ValidateFormat(BibliographyFormat format) {
        if (!Enum.IsDefined(typeof(BibliographyFormat), format)) throw new ArgumentOutOfRangeException(nameof(format), format, "Unknown bibliography format.");
    }
}

internal static class BibliographyFingerprint {
    internal static string Create(BibliographyDocument document, CancellationToken cancellationToken = default) {
        using var builder = new FingerprintBuilder(cancellationToken);
        Add(builder, document.Items.Count.ToString(CultureInfo.InvariantCulture));
        foreach (BibliographyItem item in document.Items) {
            Add(builder, item.Key); Add(builder, ((int)item.Type).ToString(CultureInfo.InvariantCulture)); Add(builder, item.NativeType);
            Add(builder, item.Title); Add(builder, item.ContainerTitle); Add(builder, item.CollectionTitle); Add(builder, item.Publisher);
            Add(builder, item.PublisherPlace); Add(builder, item.Edition); Add(builder, item.Volume); Add(builder, item.Issue);
            Add(builder, item.Pages); Add(builder, item.Abstract); Add(builder, item.Language); Add(builder, item.Url);
            Add(builder, item.Contributors.Count.ToString(CultureInfo.InvariantCulture));
            foreach (BibliographyContributor contributor in item.Contributors) {
                Add(builder, ((int)contributor.Role).ToString(CultureInfo.InvariantCulture)); Add(builder, contributor.Name.Given);
                Add(builder, contributor.Name.Family); Add(builder, contributor.Name.Literal); Add(builder, contributor.Name.Suffix);
                Add(builder, contributor.Name.DroppingParticle); Add(builder, contributor.Name.NonDroppingParticle);
                Add(builder, contributor.Name.NativeFields.Count.ToString(CultureInfo.InvariantCulture));
                foreach (BibliographyNativeField field in contributor.Name.NativeFields) { Add(builder, ((int)field.Format).ToString(CultureInfo.InvariantCulture)); Add(builder, field.Name); Add(builder, field.Value); Add(builder, field.RawValue); }
            }
            Add(builder, item.Dates.Count.ToString(CultureInfo.InvariantCulture));
            foreach (BibliographyDate date in item.Dates) {
                Add(builder, ((int)date.Role).ToString(CultureInfo.InvariantCulture)); Add(builder, date.Year?.ToString(CultureInfo.InvariantCulture));
                Add(builder, date.Month?.ToString(CultureInfo.InvariantCulture)); Add(builder, date.Day?.ToString(CultureInfo.InvariantCulture)); Add(builder, date.Literal);
                Add(builder, date.EndYear?.ToString(CultureInfo.InvariantCulture)); Add(builder, date.EndMonth?.ToString(CultureInfo.InvariantCulture)); Add(builder, date.EndDay?.ToString(CultureInfo.InvariantCulture));
                Add(builder, date.NativeFields.Count.ToString(CultureInfo.InvariantCulture));
                foreach (BibliographyNativeField field in date.NativeFields) { Add(builder, ((int)field.Format).ToString(CultureInfo.InvariantCulture)); Add(builder, field.Name); Add(builder, field.Value); Add(builder, field.RawValue); }
            }
            Add(builder, item.Identifiers.Count.ToString(CultureInfo.InvariantCulture));
            foreach (BibliographyIdentifier identifier in item.Identifiers) { Add(builder, identifier.Scheme); Add(builder, identifier.Value); }
            Add(builder, item.Keywords.Count.ToString(CultureInfo.InvariantCulture));
            foreach (string keyword in item.Keywords) Add(builder, keyword);
            Add(builder, item.Notes.Count.ToString(CultureInfo.InvariantCulture));
            foreach (string note in item.Notes) Add(builder, note);
            Add(builder, item.NativeFields.Count.ToString(CultureInfo.InvariantCulture));
            foreach (BibliographyNativeField field in item.NativeFields) {
                Add(builder, ((int)field.Format).ToString(CultureInfo.InvariantCulture)); Add(builder, field.Name); Add(builder, field.Value); Add(builder, field.RawValue);
            }
        }
        Add(builder, document.NativeEntries.Count.ToString(CultureInfo.InvariantCulture));
        foreach (BibliographyNativeEntry entry in document.NativeEntries) {
            Add(builder, ((int)entry.Format).ToString(CultureInfo.InvariantCulture)); Add(builder, entry.Kind); Add(builder, entry.Name); Add(builder, entry.Value);
        }
        return builder.Complete();
    }

    private static void Add(FingerprintBuilder builder, string? value) => builder.Add(value);

    private sealed class FingerprintBuilder : IDisposable {
        private const int CharacterChunkSize = 4096;
        private readonly CancellationToken _cancellationToken;
        private readonly IncrementalHash _hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        private readonly byte[] _buffer = new byte[CharacterChunkSize * 2];

        internal FingerprintBuilder(CancellationToken cancellationToken) {
            _cancellationToken = cancellationToken;
            cancellationToken.ThrowIfCancellationRequested();
        }

        internal void Add(string? value) {
            _cancellationToken.ThrowIfCancellationRequested();
            _buffer[0] = value == null ? (byte)0 : (byte)1;
            int length = value?.Length ?? 0;
            _buffer[1] = (byte)length;
            _buffer[2] = (byte)(length >> 8);
            _buffer[3] = (byte)(length >> 16);
            _buffer[4] = (byte)(length >> 24);
            _hash.AppendData(_buffer, 0, 5);
            if (value == null) return;
            for (int offset = 0; offset < value.Length;) {
                _cancellationToken.ThrowIfCancellationRequested();
                int count = Math.Min(CharacterChunkSize, value.Length - offset);
                for (int index = 0; index < count; index++) {
                    char character = value[offset + index];
                    _buffer[index * 2] = (byte)character;
                    _buffer[index * 2 + 1] = (byte)(character >> 8);
                }
                _hash.AppendData(_buffer, 0, count * 2);
                offset += count;
            }
            _cancellationToken.ThrowIfCancellationRequested();
        }

        internal string Complete() {
            _cancellationToken.ThrowIfCancellationRequested();
            string result = Convert.ToBase64String(_hash.GetHashAndReset());
            _cancellationToken.ThrowIfCancellationRequested();
            return result;
        }

        public void Dispose() => _hash.Dispose();
    }
}
