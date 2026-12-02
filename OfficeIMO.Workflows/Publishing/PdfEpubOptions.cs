using OfficeIMO.Ocr;

namespace OfficeIMO.Workflows;

/// <summary>Determines how selected PDF pages are represented in the generated EPUB.</summary>
public enum PdfEpubLayout {
    /// <summary>Uses reflow when all selected pages have recoverable body text, otherwise preserves the selected pages as images.</summary>
    Auto,
    /// <summary>Reconstructs a reflowable book from native and optionally recognized text.</summary>
    Reflowable,
    /// <summary>Uses one image-based fixed-layout EPUB chapter per selected PDF page.</summary>
    FixedLayout
}

/// <summary>Options for the registered PDF-to-EPUB route.</summary>
public sealed class PdfEpubOptions {
    /// <summary>Layout selection. Auto checks selected pages before choosing one layout for the book.</summary>
    public PdfEpubLayout Layout { get; set; }
    /// <summary>Publication title, overriding PDF metadata and the input filename.</summary>
    public string? Title { get; set; }
    /// <summary>Publication creator, overriding the PDF author.</summary>
    public string? Author { get; set; }
    /// <summary>Publication language, overriding the PDF catalog language.</summary>
    public string? Language { get; set; }
    /// <summary>Maximum number of selected page occurrences processed in one conversion.</summary>
    public int MaximumPages { get; set; } = 500;
    /// <summary>Rasterization resolution for fixed-layout output.</summary>
    public double RenderDpi { get; set; } = 144;
    /// <summary>Optional caller-owned OCR engine used only for pages with no detected body text.</summary>
    public IOcrEngine? OcrEngine { get; set; }
    /// <summary>Optional language or provider-specific language expression passed to the OCR engine.</summary>
    public string? OcrLanguage { get; set; }

    internal PdfEpubOptions Clone() => (PdfEpubOptions)MemberwiseClone();
}
