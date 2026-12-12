namespace OfficeIMO.Pdf;

/// <summary>Layout and resource bounds for literal text. Text is never interpreted as markup.</summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfTextImportOptions {
    /// <summary>PDF settings, including fonts and page geometry. The default is 10-point Courier.</summary>
    public PdfCreateOptions PdfOptions { get; set; } = new() { DefaultFont = PdfStandardFont.Courier, DefaultFontSize = OfficeLength.Points(10) };
    /// <summary>Explicit input encoding, or null for BOM detection followed by strict UTF-8.</summary>
    public string? EncodingName { get; set; }
    /// <summary>Tab columns counted from the start of each source line, from 1 through 32.</summary>
    public int TabSize { get; set; } = 8;
    /// <summary>Maximum decoded and tab-expanded characters.</summary>
    public int MaxCharacters { get; set; } = 16 * 1024 * 1024;
    /// <summary>Maximum generated pages, including explicit form-feed page breaks.</summary>
    public int MaxPages { get; set; } = 10_000;

    /// <summary>Copies these settings without checking them. The import checks them when it starts.</summary>
    public PdfTextImportOptions Clone() => new PdfTextImportOptions {
        PdfOptions = PdfOptions?.Clone()!, EncodingName = EncodingName, TabSize = TabSize,
        MaxCharacters = MaxCharacters, MaxPages = MaxPages
    };

    /// <summary>The checked copy one import works on.</summary>
    internal PdfTextImportOptions Snapshot() {
        if (PdfOptions == null) throw new ArgumentException("PDF settings are required.", nameof(PdfOptions));
        if (TabSize < 1 || TabSize > 32) throw new ArgumentOutOfRangeException(nameof(TabSize));
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxCharacters, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxPages, 1);
        return Clone();
    }
}
