using OfficeIMO.Pdf;

namespace OfficeIMO.Xps;

/// <summary>Native XPS/OpenXPS semantic preservation and PDF output settings.</summary>
/// <remarks>
/// Authored native structure is mapped to tagged PDF (a source without native structure stays untagged) when <see cref="PdfCreateOptions.TaggedStructureMode"/> on
/// <see cref="PdfOptions"/> is <see cref="PdfTaggedStructureMode.CatalogMarkers"/>; structure that cannot be mapped without
/// loss then throws. The default <see cref="PdfOptions"/> uses <see cref="PdfTaggedStructureMode.CatalogMarkers"/>; with
/// <see cref="PdfTaggedStructureMode.None"/> (also the value of a new <see cref="PdfCreateOptions"/>), the PDF keeps paint and
/// markup-order Unicode without semantic reconstruction. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written PDF. The
/// conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/> and
/// <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class XpsPdfExportOptions : OfficeOutputOptions {
    /// <summary>Default for <see cref="MaxSvgCharacters"/>: 256 Mi characters.</summary>
    public static long DefaultMaxSvgCharacters => 256L * 1024 * 1024;
    /// <summary>Default for <see cref="MaxPathCommands"/>: 5,000,000.</summary>
    public static long DefaultMaxPathCommands => 5_000_000;

    private PdfCreateOptions _pdfOptions = new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers };

    /// <summary>Maximum SVG characters projected across all PDF page occurrences. Defaults to <see cref="DefaultMaxSvgCharacters"/>.</summary>
    public long MaxSvgCharacters { get; set; } = DefaultMaxSvgCharacters;
    /// <summary>Maximum parsed path commands projected across all PDF page occurrences. Defaults to <see cref="DefaultMaxPathCommands"/>.</summary>
    public long MaxPathCommands { get; set; } = DefaultMaxPathCommands;
    /// <summary>PDF writer settings, including typography, compliance, encryption and tagged structure. Defaults to tagged structure. Page styling is neutral unless <see cref="PdfCreateOptions.Theme"/> is set.</summary>
    public PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Returns an independent copy of the output settings.</summary>
    public XpsPdfExportOptions Clone() => (XpsPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new XpsPdfExportOptions {
            MaxSvgCharacters = MaxSvgCharacters,
            MaxPathCommands = MaxPathCommands,
            PdfOptions = PdfOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("XPS to PDF");
        if (Progress != null) throw new ArgumentException("XPS to PDF conversion reports no progress, so Progress must stay null.", nameof(Progress));
        if (FileConflict == OfficeFileConflictPolicy.Rename)
            throw new ArgumentException("FileConflict = Rename is not supported; PDF saves write only to the path they are given.", nameof(FileConflict));
        if (MaxSvgCharacters < 1) throw new ArgumentOutOfRangeException(nameof(MaxSvgCharacters), "MaxSvgCharacters must be positive.");
        if (MaxPathCommands < 1) throw new ArgumentOutOfRangeException(nameof(MaxPathCommands), "MaxPathCommands must be positive.");
        if (PdfOptions.MaxGeneratedOutputBytes != null)
            throw new ArgumentException("Set MaxOutputBytes on XpsPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
    }

    internal static XpsPdfExportOptions CreateEffective(XpsPdfExportOptions? options) {
        XpsPdfExportOptions effective = (options ?? new XpsPdfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }

    internal PdfCreateOptions CreatePdfSnapshot() {
        PdfCreateOptions snapshot = PdfCreateOptions.CreateConversionSnapshot(PdfOptions);
        snapshot.MaxGeneratedOutputBytes = MaxOutputBytes;
        return snapshot;
    }
}
