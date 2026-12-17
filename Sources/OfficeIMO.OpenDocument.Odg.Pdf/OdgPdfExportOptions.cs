using OfficeIMO.Pdf;

namespace OfficeIMO.OpenDocument.Odg.Pdf;

/// <summary>Controls page-preserving Draw-to-PDF conversion through the shared Drawing engine.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> decides whether projection and writer loss throws or is reported.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written PDF and <see cref="PdfCreateOptions.MaxGeneratedPages"/>
/// on <see cref="PdfOptions"/> limits the drawing pages, checked before any page is projected. The conversion reports no
/// progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OdgPdfExportOptions : OfficeOutputOptions {
    /// <summary>Drawing pages converted when <see cref="PdfCreateOptions.MaxGeneratedPages"/> is not set: 1,000.</summary>
    public static int DefaultMaxGeneratedPages => 1000;

    private PdfCreateOptions _pdfOptions = new PdfCreateOptions();
    private OdfDateTimeFieldProjectionOptions _dateTimeFields = new OdfDateTimeFieldProjectionOptions();

    /// <summary>PDF writer settings. Page sizes and margins come from the drawing pages; page styling is neutral unless <see cref="PdfCreateOptions.Theme"/> is set.</summary>
    public PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Selects print-visible layers. Set false to use screen-visible layers.</summary>
    public bool ForPrint { get; set; } = true;

    /// <summary>Date/time field evaluation. The default keeps the cached display text.</summary>
    /// <remarks>Field values are formatted with the field settings' own culture, so <see cref="OfficeOutputOptions.Culture"/> must stay null.</remarks>
    public OdfDateTimeFieldProjectionOptions DateTimeFields {
        get => _dateTimeFields;
        set => _dateTimeFields = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public OdgPdfExportOptions Clone() => (OdgPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OdgPdfExportOptions {
            PdfOptions = PdfOptions.Clone(),
            ForPrint = ForPrint,
            DateTimeFields = DateTimeFields.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Draw to PDF");
        if (Progress != null) throw new ArgumentException("Draw to PDF conversion reports no progress, so Progress must stay null.", nameof(Progress));
        if (FileConflict == OfficeFileConflictPolicy.Rename)
            throw new ArgumentException("FileConflict = Rename is not supported; PDF saves write only to the path they are given.", nameof(FileConflict));
        if (PdfOptions.MaxGeneratedOutputBytes != null)
            throw new ArgumentException("Set MaxOutputBytes on OdgPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
    }

    internal static OdgPdfExportOptions CreateEffective(OdgPdfExportOptions? options) {
        OdgPdfExportOptions effective = (options ?? new OdgPdfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }

    internal PdfCreateOptions CreatePdfSnapshot() {
        PdfCreateOptions snapshot = PdfCreateOptions.CreateConversionSnapshot(PdfOptions);
        snapshot.MaxGeneratedOutputBytes = MaxOutputBytes;
        return snapshot;
    }
}
