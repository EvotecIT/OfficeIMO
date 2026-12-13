using OfficeIMO.IWork;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.PowerPoint.Pdf;

namespace OfficeIMO.Workflows.IWork;

/// <summary>Per-request read bounds and acceptance choices for an Apple workflow conversion.</summary>
public sealed class IWorkWorkflowOptions : IOfficeConversionRouteOptions {
    /// <summary>Source package and materialization limits. The workflow input limit also applies.</summary>
    public IWorkLoadOptions ReadOptions { get; set; } = new() { PreserveSourceRecords = false };
    /// <summary>Representation, partial reconstruction, preview coverage, worksheet naming and loss choices.</summary>
    /// <remarks>The workflow request owns the output limit and file conflict handling, so those two settings must keep their defaults here.</remarks>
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

    /// <summary>Copies all mutable options without checking them. The conversion checks them when it starts.</summary>
    public IWorkWorkflowOptions Clone() => new IWorkWorkflowOptions {
        ReadOptions = ReadOptions?.Clone()!,
        ConversionOptions = ConversionOptions?.Clone()!,
        PagesPdfOptions = PagesPdfOptions?.Clone()!,
        NumbersPdfOptions = NumbersPdfOptions?.Clone()!,
        KeynotePdfOptions = KeynotePdfOptions?.Clone()!
    };

    IOfficeConversionRouteOptions IOfficeConversionRouteOptions.Clone() => Clone();

    /// <inheritdoc />
    /// <exception cref="ArgumentException">An option group is null.</exception>
    /// <exception cref="NotSupportedException">Registered PDF options request encryption. Use the PDF protection workflow after conversion.</exception>
    public IOfficeConversionRouteOptions Snapshot() {
        if (ReadOptions == null) throw new ArgumentException("iWork read options cannot be null.");
        if (ConversionOptions == null) throw new ArgumentException("iWork conversion options cannot be null.");
        if (PagesPdfOptions == null) throw new ArgumentException("Pages PDF options cannot be null.");
        if (NumbersPdfOptions == null) throw new ArgumentException("Numbers PDF options cannot be null.");
        if (KeynotePdfOptions == null) throw new ArgumentException("Keynote PDF options cannot be null.");
        IWorkWorkflowOptions snapshot = Clone();
        snapshot.ReadOptions = ReadOptions.Snapshot();
        snapshot.ConversionOptions = SnapshotConversion(ConversionOptions);
        if (snapshot.PagesPdfOptions.PdfOptions?.Encryption != null
            || snapshot.NumbersPdfOptions.PdfOptions?.Encryption != null
            || snapshot.KeynotePdfOptions.PdfOptions?.Encryption != null)
            throw new NotSupportedException("Registered iWork PDF options do not support encryption. Use the PDF protection workflow after conversion.");
        return snapshot;
    }

    internal static IWorkConversionOptions SnapshotConversion(IWorkConversionOptions? options) {
        IWorkConversionOptions effective = IWorkConversionOptions.CreateEffective(options);
        if (effective.MaxOutputBytes != OfficeOutputOptions.DefaultMaxOutputBytes || effective.FileConflict != OfficeFileConflictPolicy.Replace)
            throw new ArgumentException("Set the output limit and file conflict handling on the workflow request, not on the iWork conversion options.", nameof(options));
        return effective;
    }
}
