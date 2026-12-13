using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

/// <summary>Settings for saving Access report pages as PDF.</summary>
public sealed class AccessPdfExportOptions : OfficeOutputOptions {
    /// <summary>Starts with the strict loss policy used by every Access save and export.</summary>
    public AccessPdfExportOptions() => LossPolicy = OfficeLossPolicy.Fail;

    /// <summary>Font embedded for the report text. Null uses the installed Arial, Liberation Sans or Arimo.</summary>
    public PdfEmbeddedFontFamily? Font { get; set; }

    /// <summary>Largest number of pages to write. Exceeding it fails the export. Null sets no limit.</summary>
    public int? MaxPages { get; set; }

    /// <summary>Copies the settings.</summary>
    public AccessPdfExportOptions Clone() => (AccessPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AccessPdfExportOptions { Font = Font, MaxPages = MaxPages };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() => AccessReportExtensions.ValidateOutput(this, "Access report PDF", MaxPages);
}

/// <summary>Settings for saving Access report pages as one self-contained HTML file.</summary>
public sealed class AccessHtmlExportOptions : OfficeOutputOptions {
    /// <summary>Starts with the strict loss policy used by every Access save and export.</summary>
    public AccessHtmlExportOptions() => LossPolicy = OfficeLossPolicy.Fail;

    /// <summary>Title shown by the browser.</summary>
    public string Title { get; set; } = "Access report";

    /// <summary>Largest number of pages to write. Exceeding it fails the export. Null sets no limit.</summary>
    public int? MaxPages { get; set; }

    /// <summary>Copies the settings.</summary>
    public AccessHtmlExportOptions Clone() => (AccessHtmlExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new AccessHtmlExportOptions { Title = Title, MaxPages = MaxPages };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        AccessReportExtensions.ValidateOutput(this, "Access report HTML", MaxPages);
        if (Title == null) throw new ArgumentNullException(nameof(Title));
    }
}

/// <summary>Settings for rendering Access report pages as images. A scale of one renders 96 pixels per inch.</summary>
public sealed class AccessImageExportOptions : OfficeImageExportOptions {
    /// <summary>Starts with PNG output and the strict loss policy used by every Access save and export.</summary>
    public AccessImageExportOptions() => LossPolicy = OfficeLossPolicy.Fail;

    /// <summary>Font family for the report text, from Fonts or installed on this computer. Null uses the installed Arial, Liberation Sans or Arimo.</summary>
    public string? FontFamily { get; set; }

    /// <inheritdoc />
    protected override double LogicalUnitsPerInch => 72D;

    /// <summary>Copies the settings and registered fonts.</summary>
    public new AccessImageExportOptions Clone() => (AccessImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() =>
        CopyImageExportOptionsTo(new AccessImageExportOptions { FontFamily = FontFamily });

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (FontFamily != null && string.IsNullOrWhiteSpace(FontFamily))
            throw new ArgumentException("Name a font family, or leave it null for the installed report font.", nameof(FontFamily));
    }
}
