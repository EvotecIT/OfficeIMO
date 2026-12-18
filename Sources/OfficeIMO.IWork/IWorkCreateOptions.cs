namespace OfficeIMO.IWork;

/// <summary>Page size and margins for a new Pages document.</summary>
[PowerForge.Fluent.Fluent]
public sealed class IWorkPagesCreateOptions {
    /// <summary>Gets or sets the page width. The default is US Letter, 8.5 inches.</summary>
    public OfficeLength Width { get; set; } = OfficeLength.Points(612);
    /// <summary>Gets or sets the page height. The default is US Letter, 11 inches.</summary>
    public OfficeLength Height { get; set; } = OfficeLength.Points(792);
    /// <summary>Gets or sets the left body margin. The default is one inch.</summary>
    public OfficeLength LeftMargin { get; set; } = OfficeLength.Points(72);
    /// <summary>Gets or sets the right body margin. The default is one inch.</summary>
    public OfficeLength RightMargin { get; set; } = OfficeLength.Points(72);
    /// <summary>Gets or sets the top body margin. The default is one inch.</summary>
    public OfficeLength TopMargin { get; set; } = OfficeLength.Points(72);
    /// <summary>Gets or sets the bottom body margin. The default is one inch.</summary>
    public OfficeLength BottomMargin { get; set; } = OfficeLength.Points(72);
}

/// <summary>Slide size for a new Keynote presentation.</summary>
[PowerForge.Fluent.Fluent]
public sealed class IWorkKeynoteCreateOptions {
    /// <summary>Gets or sets the slide width. The default is 960 points.</summary>
    public OfficeLength Width { get; set; } = OfficeLength.Points(960);
    /// <summary>Gets or sets the slide height. The default is 540 points.</summary>
    public OfficeLength Height { get; set; } = OfficeLength.Points(540);
}

/// <summary>Options for <see cref="IWorkNumbersDocument.Create(IWorkNumbersCreateOptions?)"/>.</summary>
/// <remarks>A new spreadsheet has nothing to choose yet; the type gives <c>Create</c> the same shape as Pages and Keynote.
/// Sheets and tables are content added to the document.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class IWorkNumbersCreateOptions {
}

/// <summary>Settings for a PNG or JPEG image added to a new Pages document or Keynote slide.</summary>
[PowerForge.Fluent.Fluent]
public sealed class IWorkImageOptions {
    /// <summary>Gets or sets the image description read by assistive technology, at most 4096 characters after line endings are normalized.</summary>
    public string? AltText { get; set; }
}
