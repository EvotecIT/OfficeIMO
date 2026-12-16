namespace OfficeIMO.Pdf;

/// <summary>Planner and raster readback evidence of a destructive crop applied to a document.</summary>
public sealed class PdfDestructiveCropResult : IPdfEditOutput {
    private readonly byte[] _pdf;
    internal PdfDestructiveCropResult(byte[] pdf, PdfMutationPlan pageTreePlan, PdfMutationPlan contentPlan, PdfRewritePreservationReport preservation, IReadOnlyList<PdfPageRenderResult> renders) { _pdf = (byte[])pdf.Clone(); PageTreePlan = pageTreePlan; ContentPlan = contentPlan; PreservationReport = preservation; Renders = renders; }
    /// <summary>Plan authorizing page-boundary and coordinate changes.</summary>
    public PdfMutationPlan PageTreePlan { get; }
    /// <summary>Plan authorizing destructive content replacement.</summary>
    public PdfMutationPlan ContentPlan { get; }
    /// <summary>Non-target structure preservation proof.</summary>
    public PdfRewritePreservationReport PreservationReport { get; }
    /// <summary>Raster artifacts used to replace selected pages.</summary>
    public IReadOnlyList<PdfPageRenderResult> Renders { get; }
    /// <summary>Returns a defensive copy of the destructively cropped PDF.</summary>
    public byte[] ToBytes() => (byte[])_pdf.Clone();
    byte[] IPdfEditOutput.PdfBytes => PdfBytes;
    PdfLoadOptions? IPdfEditOutput.EditReadOptions => EditReadOptions;
    internal byte[] PdfBytes => _pdf;
    internal PdfLoadOptions? EditReadOptions { get; }
}
