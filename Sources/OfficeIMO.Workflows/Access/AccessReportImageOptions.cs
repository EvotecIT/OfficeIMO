using OfficeIMO.Drawing;

namespace OfficeIMO.Workflows;

/// <summary>Image settings for fixed Access report pages. A scale of one renders 96 pixels per inch.</summary>
public sealed class AccessReportImageOptions : OfficeImageExportOptions {
    /// <summary>Starts with PNG output and rejects lossy substitutions by default.</summary>
    public AccessReportImageOptions() => LossPolicy = OfficeLossPolicy.Fail;

    /// <summary>Regular face used at each page’s default text size. Register the face in the scoped Fonts collection.</summary>
    public string FontFamily { get; set; } = "Arial";

    /// <inheritdoc />
    protected override double LogicalUnitsPerInch => 72D;

    /// <summary>Copies the report settings and registered fonts.</summary>
    public new AccessReportImageOptions Clone() => (AccessReportImageOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() =>
        CopyImageExportOptionsTo(new AccessReportImageOptions { FontFamily = FontFamily });

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
        if (string.IsNullOrWhiteSpace(FontFamily) || !Fonts.Faces.Any(face =>
            face.Style == OfficeFontStyle.Regular && face.FamilyName.Equals(FontFamily, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException("Register the regular report font in Fonts.", nameof(FontFamily));
    }
}
