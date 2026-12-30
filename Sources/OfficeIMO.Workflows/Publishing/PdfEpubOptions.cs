using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;

namespace OfficeIMO.Workflows;

/// <summary>Determines how selected PDF pages are represented in the generated EPUB.</summary>
public enum PdfEpubLayout {
    /// <summary>Uses reflow for pages with recoverable body text and preserves unresolved pages as fixed-layout images.</summary>
    Auto,
    /// <summary>Reconstructs a reflowable book from native and optionally recognized text.</summary>
    Reflowable,
    /// <summary>Uses one image-based fixed-layout EPUB chapter per selected PDF page.</summary>
    FixedLayout
}

/// <summary>Options for the registered PDF-to-EPUB route.</summary>
/// <remarks>
/// Loss handling and the input and output byte limits come from the route's <see cref="OfficeConversionOptions"/>.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfEpubOptions {
    private PdfOcrMergeOptions _ocrOptions = new PdfOcrMergeOptions();

    /// <summary>Layout selection. Auto selects the layout for each page.</summary>
    public PdfEpubLayout Layout { get; set; }
    /// <summary>Publication title, overriding PDF metadata and the input filename.</summary>
    public string? Title { get; set; }
    /// <summary>Publication creator, overriding the PDF author.</summary>
    public string? Author { get; set; }
    /// <summary>Publication language, overriding the PDF catalog language.</summary>
    public string? Language { get; set; }
    /// <summary>Maximum number of selected page occurrences processed in one conversion, including pages sent to OCR. Defaults to 10,000.</summary>
    public int MaxPages { get; set; } = 10_000;
    /// <summary>Rasterization resolution for fixed-layout output.</summary>
    public double RenderDpi { get; set; } = 144;
    /// <summary>Optional caller-owned OCR engine used only for pages with no detected body text.</summary>
    public IOcrEngine? OcrEngine { get; set; }

    /// <summary>Optional one-based source pages eligible for OCR. Only selected pages without body text are recognized.</summary>
    public OfficePageSelector? OcrPages { get; set; }

    /// <summary>
    /// OCR recognition settings used with <see cref="OcrEngine"/>: language, rendering resolution, confidence thresholds,
    /// provider limits and timeouts. The conversion supplies the read settings, source name, page regions and page limit
    /// (<see cref="MaxPages"/>) itself and always reconstructs layout, so choose pages with <see cref="OcrPages"/>.
    /// </summary>
    public PdfOcrMergeOptions OcrOptions {
        get => _ocrOptions;
        set => _ocrOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Optional callback to inspect and edit proposed chapter starts when the source has no bookmarks.
    /// The callback runs synchronously before writing, on reflowable content. Remove a start to keep it
    /// in the preceding chapter, change its title, or add a start at a valid block. Fixed-layout pages, and
    /// the first reflowable page after one, always start their own chapter and are not part of the plan.</summary>
    public Action<IList<PdfEpubChapterStart>>? EditChapterPlan { get; set; }

    /// <summary>Creates an independent copy of these settings. The OCR engine and chapter callback keep their identity.</summary>
    public PdfEpubOptions Clone() {
        var copy = (PdfEpubOptions)MemberwiseClone();
        copy._ocrOptions = _ocrOptions.Clone();
        return copy;
    }
}
