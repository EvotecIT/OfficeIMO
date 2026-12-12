using OfficeIMO.IWork;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.PowerPoint.Pdf;

namespace OfficeIMO.Workflows.IWork;

/// <summary>Per-request read bounds and acceptance choices for an Apple workflow conversion.</summary>
public sealed class IWorkWorkflowOptions : IOfficeConversionRouteOptions {
    /// <summary>Source package and materialization limits. The workflow input limit also applies.</summary>
    public IWorkLoadOptions ReadOptions { get; set; } = new() { PreserveSourceRecords = false };
    /// <summary>Representation, partial reconstruction, preview coverage, and worksheet naming choices.</summary>
    public IWorkConversionOptions ConversionOptions { get; set; } = new() { RequireCompleteVisualCoverage = true };
    /// <summary>Pages PDF layout and font options, snapshotted for each request.</summary>
    public WordPdfExportOptions PagesPdfOptions { get; set; } = new();
    /// <summary>Numbers PDF layout and font options. Sheet/row selection and print-area clipping are rejected.</summary>
    public ExcelPdfExportOptions NumbersPdfOptions { get; set; } = new() {
        WorksheetFeatures = ExcelPdfWorksheetFeatures.All & ~(ExcelPdfWorksheetFeatures.SheetVisibility | ExcelPdfWorksheetFeatures.HiddenRowsAndColumns | ExcelPdfWorksheetFeatures.PrintAreas)
    };
    /// <summary>Keynote PDF layout and font options. Both layouts render every slide.</summary>
    /// <remarks>Select notes pages to include speaker notes, or explicitly disable speaker notes to publish slide pages without them.</remarks>
    public PowerPointPdfExportOptions KeynotePdfOptions { get; set; } = new() { Content = PowerPointPdfContent.Default | PowerPointPdfContent.HiddenSlides };

    /// <summary>Validates and copies all mutable options for one request.</summary>
    /// <exception cref="NotSupportedException">Registered PDF options request encryption. Use the PDF protection workflow after conversion.</exception>
    public IWorkWorkflowOptions Clone() {
        var snapshot = new IWorkWorkflowOptions {
            ReadOptions = (ReadOptions ?? throw new ArgumentException("iWork read options cannot be null.")).Clone(),
            ConversionOptions = (ConversionOptions ?? throw new ArgumentException("iWork conversion options cannot be null.")).Clone(),
            PagesPdfOptions = (PagesPdfOptions ?? throw new ArgumentException("Pages PDF options cannot be null.")).Clone(),
            NumbersPdfOptions = (NumbersPdfOptions ?? throw new ArgumentException("Numbers PDF options cannot be null.")).Clone(),
            KeynotePdfOptions = (KeynotePdfOptions ?? throw new ArgumentException("Keynote PDF options cannot be null.")).Clone()
        };
        if (snapshot.PagesPdfOptions.PdfOptions?.Encryption != null
            || snapshot.NumbersPdfOptions.PdfOptions?.Encryption != null
            || snapshot.KeynotePdfOptions.PdfOptions?.Encryption != null)
            throw new NotSupportedException("Registered iWork PDF options do not support encryption. Use the PDF protection workflow after conversion.");
        return snapshot;
    }

    /// <inheritdoc />
    public IOfficeConversionRouteOptions Snapshot() => Clone();
}
