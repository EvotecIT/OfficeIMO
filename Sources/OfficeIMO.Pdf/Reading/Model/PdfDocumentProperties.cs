namespace OfficeIMO.Pdf;

/// <summary>
/// Standard PDF document properties stored in the Info dictionary. Raw XMP metadata is exposed separately.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfDocumentProperties {
    private DateTimeOffset? _creationDate;
    private DateTimeOffset? _modificationDate;
    /// <summary>Document title.</summary>
    public string? Title { get; set; }
    /// <summary>Document author.</summary>
    public string? Author { get; set; }
    /// <summary>Document subject.</summary>
    public string? Subject { get; set; }
    /// <summary>Document keywords.</summary>
    public string? Keywords { get; set; }
    /// <summary>Print trapping status from the Info dictionary.</summary>
    public PdfTrappingStatus? TrappingStatus { get; set; }
    /// <summary>Document creation date from the Info dictionary.</summary>
    public DateTimeOffset? Created {
        get => _creationDate;
        set {
            _creationDate = value;
            CreationDateRaw = null;
            CreationDateIsProductionPrecise = false;
        }
    }
    /// <summary>Document modification date from the Info dictionary.</summary>
    public DateTimeOffset? Modified {
        get => _modificationDate;
        set {
            _modificationDate = value;
            ModificationDateRaw = null;
            ModificationDateIsProductionPrecise = false;
        }
    }
    internal string? CreationDateRaw { get; private set; }
    internal string? ModificationDateRaw { get; private set; }
    internal bool CreationDateIsProductionPrecise { get; set; }
    internal bool ModificationDateIsProductionPrecise { get; set; }
    /// <summary>PDF/X version from <c>GTS_PDFXVersion</c> in the Info dictionary.</summary>
    public string? PdfXVersion { get; set; }
    /// <summary>PDF/X conformance from <c>GTS_PDFXConformance</c> in the Info dictionary.</summary>
    public string? PdfXConformance { get; set; }

    internal bool HasContent =>
        !string.IsNullOrEmpty(Title) ||
        !string.IsNullOrEmpty(Author) ||
        !string.IsNullOrEmpty(Subject) ||
        !string.IsNullOrEmpty(Keywords) ||
        TrappingStatus.HasValue ||
        Created.HasValue ||
        Modified.HasValue ||
        !string.IsNullOrEmpty(PdfXVersion) ||
        !string.IsNullOrEmpty(PdfXConformance);

    internal void SetCreationDateFromSource(DateTimeOffset? value, string? raw, bool productionPrecise) {
        _creationDate = value;
        CreationDateRaw = value.HasValue ? raw : null;
        CreationDateIsProductionPrecise = productionPrecise;
    }

    internal void SetModificationDateFromSource(DateTimeOffset? value, string? raw, bool productionPrecise) {
        _modificationDate = value;
        ModificationDateRaw = value.HasValue ? raw : null;
        ModificationDateIsProductionPrecise = productionPrecise;
    }

    internal PdfDocumentProperties Clone() {
        var clone = new PdfDocumentProperties {
            Title = Title,
            Author = Author,
            Subject = Subject,
            Keywords = Keywords,
            TrappingStatus = TrappingStatus,
            PdfXVersion = PdfXVersion,
            PdfXConformance = PdfXConformance
        };
        clone.CopySourceDatesFrom(this);
        return clone;
    }

    internal bool HasOnlyDocumentInformationText =>
        TrappingStatus is null && Created is null && Modified is null && PdfXVersion is null && PdfXConformance is null;

    internal void CopySourceDatesFrom(PdfDocumentProperties source) {
        Guard.NotNull(source, nameof(source));
        SetCreationDateFromSource(source.Created, source.CreationDateRaw, source.CreationDateIsProductionPrecise);
        SetModificationDateFromSource(source.Modified, source.ModificationDateRaw, source.ModificationDateIsProductionPrecise);
    }
}
