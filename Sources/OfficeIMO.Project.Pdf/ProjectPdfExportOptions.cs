using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Project.Pdf;

/// <summary>Controls how a Project report is written to PDF.</summary>
/// <remarks>
/// Page size, margins and the page limit come from <see cref="ProjectViewOptions"/>. <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// limits the written PDF. <see cref="OfficeOutputOptions.Culture"/> formats the dates, work hours, costs and lags of the
/// report; null keeps them invariant. No progress is reported, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class ProjectPdfExportOptions : OfficeOutputOptions {
    private PdfCreateOptions _pdfOptions = new PdfCreateOptions();

    /// <summary>PDF writer settings, such as fonts, compliance and encryption. The report replaces the page size and margins.</summary>
    public PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Fonts and text shaping used to measure and draw the report. Null uses the fonts built into OfficeIMO.</summary>
    public OfficeRenderingProfile? Typography { get; set; }

    /// <summary>Creates an independent copy of these settings.</summary>
    public ProjectPdfExportOptions Clone() => (ProjectPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new ProjectPdfExportOptions { PdfOptions = PdfOptions.Clone(), Typography = Typography };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Project to PDF export reports no progress, so Progress must stay null.", nameof(Progress));
        if (FileConflict == OfficeFileConflictPolicy.Rename)
            throw new ArgumentException("FileConflict = Rename is not supported; PDF saves write only to the path they are given.", nameof(FileConflict));
        if (PdfOptions.MaxGeneratedOutputBytes != null)
            throw new ArgumentException("Set MaxOutputBytes on ProjectPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
        CreateWriterOptions().Validate();
    }

    /// <summary>Writer settings for one report. Pages take their size and margins from the view, so the caller's page geometry is not used.</summary>
    internal PdfCreateOptions CreateWriterOptions() {
        PdfCreateOptions writer = PdfCreateOptions.CreateConversionSnapshot(PdfOptions);
        var defaults = new PdfCreateOptions();
        writer.PageWidth = defaults.PageWidth; writer.PageHeight = defaults.PageHeight;
        writer.MarginLeft = defaults.MarginLeft; writer.MarginRight = defaults.MarginRight;
        writer.MarginTop = defaults.MarginTop; writer.MarginBottom = defaults.MarginBottom;
        writer.MaxGeneratedOutputBytes = MaxOutputBytes;
        return writer;
    }

    internal static ProjectPdfExportOptions CreateEffective(ProjectPdfExportOptions? options) {
        ProjectPdfExportOptions effective = (options ?? new ProjectPdfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }
}
