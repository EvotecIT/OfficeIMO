using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>Options for rendering PDF pages to images, shared by every PDF page-image entry point.</summary>
/// <remarks>
/// PDF measures pages in points, so <see cref="OfficeImageExportOptions.Scale"/> 1 renders at 96 DPI, as in every other
/// format. <see cref="ForDisplay"/> and <see cref="ForPrint"/> return the settings used for on-screen viewing and
/// printing.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfImageExportOptions : OfficeImageExportOptions {
    /// <summary>Default per-page encoded-output limit: 64 MiB.</summary>
    public static long DefaultMaxOutputBytesPerPage => 64L * 1024L * 1024L;

    /// <summary>Raster pixel limit used by <see cref="ForDisplay"/> and <see cref="ForPrint"/>: 16 million pixels.</summary>
    public static long ViewerMaxRasterPixels => 16_000_000L;

    /// <inheritdoc />
    protected override double LogicalUnitsPerInch => 72D;

    /// <summary>
    /// What the rendered pages are for. <see cref="PdfImageTarget.Print"/> paints only annotations marked for printing and
    /// checks the document's printing permission. Defaults to <see cref="PdfImageTarget.Display"/>.
    /// </summary>
    public PdfImageTarget Target { get; set; }

    /// <summary>Maximum distinct capability diagnostics retained while rendering one page.</summary>
    public int MaxDiagnosticsPerPage { get; set; } = 1_000;

    /// <summary>Maximum aggregate capability diagnostic characters retained while rendering one page.</summary>
    public int MaxDiagnosticCharactersPerPage { get; set; } = 1 * 1024 * 1024;

    /// <summary>Maximum encoded bytes for one page. Defaults to <see cref="DefaultMaxOutputBytesPerPage"/>.</summary>
    public long MaxOutputBytesPerPage { get; set; } = DefaultMaxOutputBytesPerPage;

    /// <summary>
    /// Lets <see cref="PdfDocumentRenderer.Pages"/> return a failed per-page result instead of throwing when one page cannot
    /// be rendered. Exports that return <see cref="OfficeImageExportResult"/> have no failed-page result, so they reject
    /// <see langword="true"/>. Defaults to <see langword="false"/>.
    /// </summary>
    public bool ContinueOnError { get; set; }

    /// <summary>
    /// Settings for on-screen viewing: PNG output at 96 DPI within <see cref="ViewerMaxRasterPixels"/> pixels per page.
    /// Raster output exposes only pixels, so documents that restrict content copying still render.
    /// </summary>
    /// <returns>New options; change them freely.</returns>
    public static PdfImageExportOptions ForDisplay() => new() { MaxRasterPixels = ViewerMaxRasterPixels };

    /// <summary>
    /// Settings for printing: PNG output at 150 DPI within <see cref="ViewerMaxRasterPixels"/> pixels per page, painting only
    /// annotations marked for printing after checking the printing permission. Documents that permit only low-quality
    /// printing reject a density above 150 DPI.
    /// </summary>
    /// <returns>New options; change them freely.</returns>
    public static PdfImageExportOptions ForPrint() => new() {
        Target = PdfImageTarget.Print,
        Scale = 150D / 96D,
        MaxRasterPixels = ViewerMaxRasterPixels
    };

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
    /// <param name="faces">Faces to draw with. Missing styles fall back the way <see cref="OfficeImageExportOptions.Fonts"/> resolves them, and text in those styles is still reported as an approximation.</param>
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
        AddStandardFontFace(normal, bold: false, italic: false, faces.FamilyName);
        if (faces.BoldSnapshot is { } bold) {
            Fonts.Add(pdfFamily, bold, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
            AddStandardFontFace(normal, bold: true, italic: false, faces.FamilyName);
        }
        if (faces.ItalicSnapshot is { } italic) {
            Fonts.Add(pdfFamily, italic, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Italic));
            AddStandardFontFace(normal, bold: false, italic: true, faces.FamilyName);
        }
        if (faces.BoldItalicSnapshot is { } boldItalic) {
            Fonts.Add(pdfFamily, boldItalic, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold | OfficeFontStyle.Italic));
            AddStandardFontFace(normal, bold: true, italic: true, faces.FamilyName);
        }
        return this;
    }

    // Keyed by the exact standard face, so a style drawn from another face (synthetic bold or italic) stays a loss.
    private void AddStandardFontFace(PdfStandardFont family, bool bold, bool italic, string name) =>
        (_standardFontFaces ??= new Dictionary<PdfStandardFont, string>())[
            PdfStandardFontMapper.GetStyledFont(family, bold, italic)] = name;

    internal string? GetStandardFontFaces(PdfStandardFont? face) =>
        face is { } value && _standardFontFaces is { } faces && faces.TryGetValue(value, out string? name) ? name : null;

    /// <summary>Creates an independent copy of these settings. Values are validated when an export uses them.</summary>
    public new PdfImageExportOptions Clone() => (PdfImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        PdfImageExportOptions clone = CopyImageExportOptionsTo(new PdfImageExportOptions());
        clone.Target = Target;
        clone.MaxDiagnosticsPerPage = MaxDiagnosticsPerPage;
        clone.MaxDiagnosticCharactersPerPage = MaxDiagnosticCharactersPerPage;
        clone.MaxOutputBytesPerPage = MaxOutputBytesPerPage;
        clone.ContinueOnError = ContinueOnError;
        if (_standardFontFaces is { } faces) clone._standardFontFaces = new Dictionary<PdfStandardFont, string>(faces);
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        base.ValidateCore();
#pragma warning disable CA2263 // Generic Enum.IsDefined is unavailable on netstandard2.0.
        if (!Enum.IsDefined(typeof(PdfImageTarget), Target)) throw new ArgumentOutOfRangeException(nameof(Target));
#pragma warning restore CA2263
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDiagnosticsPerPage);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDiagnosticCharactersPerPage);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxOutputBytesPerPage);
    }

    /// <summary>Rejects <see cref="ContinueOnError"/> on an entry point that has no failed-page result.</summary>
    internal void RejectContinueOnError() {
        if (ContinueOnError) {
            throw new ArgumentException("Image export results have no failed-page state, so ContinueOnError must stay false. Use PdfDocumentRenderer.Pages for per-page failure reports.", nameof(ContinueOnError));
        }
    }
}
