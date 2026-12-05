namespace OfficeIMO.Pdf;

/// <summary>Optional accessibility attributes for a canvas structure container.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfCanvasStructureOptions {
    private string? _alternativeText;
    private string? _language;
    private PdfCanvasTableHeaderScope? _headerScope;
    private PdfListNumbering? _listNumbering;
    private int _columnSpan = 1;
    private int _rowSpan = 1;
    private List<PdfEmbeddedFile>? _associatedFiles;
    private long _maxAssociatedFileBytes = PdfAttachmentAdmission.DefaultMaximumFileBytes;
    private long _maxTotalAssociatedFileBytes = PdfAttachmentAdmission.DefaultMaximumTotalBytes;
    private long _totalAssociatedFileBytes;

    internal string? StructureElementKey { get; set; }
    /// <summary>THead, TBody or TFoot for a <see cref="PdfCanvasStructureRole.TableBody"/> row group; null keeps TBody.</summary>
    internal string? TableRowGroupType { get; set; }
    /// <summary>Marks a paragraph the adapter generated around loose text rather than an authored paragraph.</summary>
    internal bool IsAnonymousBlock { get; set; }
    /// <summary>Explicit sibling order supplied by an owning source adapter; null retains arrival order.</summary>
    internal long? LogicalOrder { get; set; }

    /// <summary>Semantic label style for a List container. Null leaves the attribute unspecified.</summary>
    public PdfListNumbering? ListNumbering {
        get => _listNumbering;
        set {
            if (value.HasValue && (value.Value < PdfListNumbering.None || value.Value > PdfListNumbering.Description))
                throw new ArgumentOutOfRangeException(nameof(ListNumbering));
            _listNumbering = value;
        }
    }

    /// <summary>Alternative text associated with the structure container.</summary>
    public string? AlternativeText {
        get => _alternativeText;
        set {
            if (value != null) Guard.NotNullOrWhiteSpace(value, nameof(AlternativeText));
            _alternativeText = value?.Trim();
        }
    }

    /// <summary>Optional language tag for this structure and its descendants, for example "fr-FR". Null inherits the parent language.</summary>
    /// <remarks>Uses the language-tag syntax accepted by PDF compliance assessment; rejects empty values and control characters.</remarks>
    public string? Language {
        get => _language;
        set {
            if (value != null) {
                Guard.NotNullOrWhiteSpace(value, nameof(Language));
                if (value.Any(char.IsControl)) throw new ArgumentException("PDF structure language cannot contain control characters.", nameof(Language));
                if (!PdfComplianceAnalyzer.IsValidPdfLanguageTag(value))
                    throw new ArgumentException("PDF structure language must have valid language-tag syntax, for example fr-FR.", nameof(Language));
            }
            _language = value?.Trim();
        }
    }

    /// <summary>Row, column, or combined scope for a table-header cell.</summary>
    public PdfCanvasTableHeaderScope? HeaderScope {
        get => _headerScope;
        set {
            if (value.HasValue && ((int)value.Value < (int)PdfCanvasTableHeaderScope.Row || (int)value.Value > (int)PdfCanvasTableHeaderScope.Both)) {
                throw new ArgumentOutOfRangeException(nameof(HeaderScope));
            }
            _headerScope = value;
        }
    }

    /// <summary>Number of table columns occupied by a tagged cell.</summary>
    public int ColumnSpan {
        get => _columnSpan;
        set => _columnSpan = ValidateSpan(value, nameof(ColumnSpan));
    }

    /// <summary>Number of table rows occupied by a tagged cell.</summary>
    public int RowSpan {
        get => _rowSpan;
        set => _rowSpan = ValidateSpan(value, nameof(RowSpan));
    }

    /// <summary>Maximum payload bytes in each file admitted to this structure element. Defaults to 128 MiB.</summary>
    /// <remarks>Must be positive. Set an explicit larger value for trusted larger files. The document's <see cref="PdfCreateOptions.MaxEmbeddedFileBytes"/> also applies at emission. This does not limit defensive copies or peak process memory.</remarks>
    public long MaxAssociatedFileBytes {
        get => _maxAssociatedFileBytes;
        set {
            PdfAttachmentAdmission.ValidateMaximum(value, nameof(MaxAssociatedFileBytes));
            ValidateAssociatedFileLimits(value, _maxTotalAssociatedFileBytes);
            _maxAssociatedFileBytes = value;
        }
    }

    /// <summary>Maximum aggregate payload bytes admitted to this structure element. Defaults to 256 MiB.</summary>
    /// <remarks>Must be positive. The document's <see cref="PdfCreateOptions.MaxTotalEmbeddedFileBytes"/> separately bounds distinct emitted attachments. This does not limit snapshot multiplicity or peak process memory.</remarks>
    public long MaxTotalAssociatedFileBytes {
        get => _maxTotalAssociatedFileBytes;
        set {
            PdfAttachmentAdmission.ValidateMaximum(value, nameof(MaxTotalAssociatedFileBytes));
            ValidateAssociatedFileLimits(_maxAssociatedFileBytes, value);
            _maxTotalAssociatedFileBytes = value;
        }
    }

    /// <summary>Files associated with this structure element. Returned descriptions and payloads are independent copies.</summary>
    public IReadOnlyList<PdfEmbeddedFile> AssociatedFiles => _associatedFiles == null
        ? Array.Empty<PdfEmbeddedFile>()
        : _associatedFiles.Select(file => file.Clone()).ToList().AsReadOnly();

    /// <summary>Associates a snapshot of an embedded file with this structure element.</summary>
    /// <remarks>Requires <see cref="PdfTaggedStructureMode.CatalogMarkers"/>. A MIME type is required. File names must be unique within the generated document,
    /// except that identical structure attachments may share one file specification. Plain PDF output
    /// uses PDF 2.0 for these associations; PDF/A-3 groundwork uses PDF 1.7. This does not request or prove conformance.</remarks>
    /// <exception cref="InvalidDataException">The payload or projected structure collection exceeds its configured byte limit.</exception>
    public PdfCanvasStructureOptions AddAssociatedFile(PdfEmbeddedFile file) {
        Guard.NotNull(file, nameof(file));
        if (string.IsNullOrWhiteSpace(file.MimeType))
            throw new ArgumentException("A structure-associated file requires a MIME type.", nameof(file));
        if (_associatedFiles?.Any(existing => string.Equals(existing.FileName, file.FileName, StringComparison.Ordinal)) == true)
            throw new ArgumentException("Structure-associated file names must be unique.", nameof(file));
        PdfAttachmentAdmission.EnsureFileBytes(file.ByteLength, MaxAssociatedFileBytes, file.FileName);
        long projectedBytes = PdfAttachmentAdmission.GetProjectedBytes(_totalAssociatedFileBytes, file.ByteLength, MaxTotalAssociatedFileBytes);
        PdfEmbeddedFile snapshot = file.Clone();
        (_associatedFiles ??= new List<PdfEmbeddedFile>()).Add(snapshot);
        _totalAssociatedFileBytes = projectedBytes;
        return this;
    }

    // Owned snapshots are never exposed or mutated. Clones can share payload descriptions without
    // making an additional byte-array copy for every page fragment of the same structure element.
    internal IReadOnlyList<PdfEmbeddedFile> AssociatedFileSnapshots => _associatedFiles ?? (IReadOnlyList<PdfEmbeddedFile>)Array.Empty<PdfEmbeddedFile>();

    internal PdfCanvasStructureOptions Clone() {
        ValidateAssociatedFileLimits(_maxAssociatedFileBytes, _maxTotalAssociatedFileBytes);
        return new PdfCanvasStructureOptions {
            AlternativeText = AlternativeText,
            Language = Language,
            HeaderScope = HeaderScope,
            ColumnSpan = ColumnSpan,
            RowSpan = RowSpan,
            MaxAssociatedFileBytes = MaxAssociatedFileBytes,
            MaxTotalAssociatedFileBytes = MaxTotalAssociatedFileBytes,
            _totalAssociatedFileBytes = _totalAssociatedFileBytes,
            StructureElementKey = StructureElementKey,
            TableRowGroupType = TableRowGroupType,
            IsAnonymousBlock = IsAnonymousBlock,
            LogicalOrder = LogicalOrder,
            ListNumbering = ListNumbering,
            _associatedFiles = _associatedFiles == null ? null : new List<PdfEmbeddedFile>(_associatedFiles)
        };
    }

    private void ValidateAssociatedFileLimits(long maximumFileBytes, long maximumTotalBytes) {
        long totalBytes = 0L;
        if (_associatedFiles == null) return;
        foreach (PdfEmbeddedFile file in _associatedFiles) {
            PdfAttachmentAdmission.EnsureFileBytes(file.ByteLength, maximumFileBytes, file.FileName);
            totalBytes = PdfAttachmentAdmission.GetProjectedBytes(totalBytes, file.ByteLength, maximumTotalBytes);
        }
    }

    private static int ValidateSpan(int value, string parameterName) {
        if (value < 1 || value > 1000) throw new ArgumentOutOfRangeException(parameterName, "Canvas table spans must be between 1 and 1000.");
        return value;
    }
}
