using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Format-neutral options for dependency-free PDF page image export.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfImageExportOptions : OfficeImageExportOptions {
    /// <summary>Creates PDF image-export options with a conservative 100-page batch limit.</summary>
    public PdfImageExportOptions() {
        MaximumOutputCount = 100;
    }

    /// <inheritdoc />
    public override double LogicalUnitsPerInch => 72D;

    /// <summary>Optional maximum output width or height in pixels.</summary>
    public int? ThumbnailMaxDimension { get; set; }

    /// <summary>Maximum distinct capability diagnostics retained while exporting one page.</summary>
    public int MaxDiagnosticsPerPage { get; set; } = 1_000;

    /// <summary>Maximum aggregate capability diagnostic characters retained while exporting one page.</summary>
    public int MaxDiagnosticCharactersPerPage { get; set; } = 1 * 1024 * 1024;

    private Dictionary<PdfStandardFont, string>? _standardFontFaces;

    /// <summary>
    /// Draws unembedded text in one standard PDF font family with the supplied faces and reports that substitution as
    /// information instead of a fidelity loss.
    /// </summary>
    /// <remarks>
    /// Glyph positions still come from the standard font metrics, so supply metric-compatible faces. The faces are added
    /// to <see cref="OfficeImageExportOptions.Fonts"/> under the family's PDF name.
    /// </remarks>
    /// <param name="family">Helvetica, Times or Courier, given as any face of the family.</param>
    /// <param name="faces">Faces to draw with. Missing styles fall back the way <see cref="OfficeImageExportOptions.Fonts"/> resolves them.</param>
    /// <returns>These options.</returns>
    public PdfImageExportOptions UseStandardFontFaces(PdfStandardFont family, PdfEmbeddedFontFamily faces) {
        Guard.NotNull(faces, nameof(faces));
        PdfStandardFont normal = PdfStandardFontMapper.GetFontFamily(family);
        string pdfFamily = normal switch {
            PdfStandardFont.TimesRoman => "Times",
            PdfStandardFont.Courier => "Courier",
            _ => "Helvetica"
        };
        Fonts.Add(pdfFamily, faces.RegularSnapshot);
        if (faces.BoldSnapshot is { } bold) Fonts.Add(pdfFamily, bold, OfficeFontStyle.Bold);
        if (faces.ItalicSnapshot is { } italic) Fonts.Add(pdfFamily, italic, OfficeFontStyle.Italic);
        if (faces.BoldItalicSnapshot is { } boldItalic) Fonts.Add(pdfFamily, boldItalic, OfficeFontStyle.Bold | OfficeFontStyle.Italic);
        (_standardFontFaces ??= new Dictionary<PdfStandardFont, string>())[normal] = faces.FamilyName;
        return this;
    }

    internal string? GetStandardFontFaces(PdfStandardFont? family) =>
        family is { } value && _standardFontFaces is { } faces && faces.TryGetValue(value, out string? name) ? name : null;

    internal PdfImageExportOptions Clone() {
        PdfImageExportOptions clone = CopyImageExportOptionsTo(new PdfImageExportOptions());
        clone.ThumbnailMaxDimension = ThumbnailMaxDimension;
        clone.MaxDiagnosticsPerPage = MaxDiagnosticsPerPage;
        clone.MaxDiagnosticCharactersPerPage = MaxDiagnosticCharactersPerPage;
        if (_standardFontFaces is { } faces) clone._standardFontFaces = new Dictionary<PdfStandardFont, string>(faces);
        return clone;
    }

    internal double ResolveScale(OfficeDrawing drawing) {
        Guard.NotNull(drawing, nameof(drawing));
        return ResolveScale(drawing.Width, drawing.Height);
    }

    internal double ResolveScale(double width, double height) {
        double scale = Scale;
        if (ThumbnailMaxDimension.HasValue) {
            scale = Math.Min(scale, ThumbnailMaxDimension.Value / Math.Max(width, height));
        }
        return scale;
    }

    internal void Validate() {
        ValidateImageExportOptions();
        if (ThumbnailMaxDimension.HasValue && ThumbnailMaxDimension.Value < 1) {
            throw new ArgumentOutOfRangeException(nameof(ThumbnailMaxDimension));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDiagnosticsPerPage);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDiagnosticCharactersPerPage);
    }
}
