using OfficeIMO.Pdf;

namespace OfficeIMO.Publisher.Pdf;

/// <summary>Controls page-preserving Publisher-to-PDF conversion.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written PDF. The conversion formats no culture-dependent values
/// and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PublisherPdfExportOptions : OfficeOutputOptions {
    private PdfCreateOptions _pdfOptions = new PdfCreateOptions();

    /// <summary>PDF writer settings. Source page sizes and zero margins take precedence; page styling is neutral unless <see cref="PdfCreateOptions.Theme"/> is set.</summary>
    public PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public PublisherPdfExportOptions Clone() => (PublisherPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PublisherPdfExportOptions { PdfOptions = PdfOptions.Clone() };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Publisher to PDF");
        if (Progress != null) throw new ArgumentException("Publisher to PDF conversion reports no progress, so Progress must stay null.", nameof(Progress));
        if (FileConflict == OfficeFileConflictPolicy.Rename)
            throw new ArgumentException("FileConflict = Rename is not supported; PDF saves write only to the path they are given.", nameof(FileConflict));
        if (PdfOptions.MaxGeneratedOutputBytes != null)
            throw new ArgumentException("Set MaxOutputBytes on PublisherPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
    }

    internal static PublisherPdfExportOptions CreateEffective(PublisherPdfExportOptions? options) {
        PublisherPdfExportOptions effective = (options ?? new PublisherPdfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }

    internal PdfCreateOptions CreatePdfSnapshot() {
        PdfCreateOptions snapshot = PdfCreateOptions.CreateConversionSnapshot(PdfOptions);
        snapshot.MaxGeneratedOutputBytes = MaxOutputBytes;
        return snapshot;
    }
}
