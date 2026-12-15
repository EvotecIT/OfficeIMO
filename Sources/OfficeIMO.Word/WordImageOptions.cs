namespace OfficeIMO.Word;

/// <summary>Controls image placement and metadata when adding an image to a Word document.</summary>
[PowerForge.Fluent.Fluent]
public sealed class WordImageOptions {
    /// <summary>Gets or sets the source name stored for an image added from a stream or bytes. When not set, the name follows the detected image format.</summary>
    public string? FileName { get; set; }
    /// <summary>Gets or sets text wrapping.</summary>
    public WordTextWrapping Wrapping { get; set; } = WordTextWrapping.InLineWithText;
    /// <summary>Gets or sets the image's accessible title.</summary>
    public string? AltTextTitle { get; set; }
    /// <summary>Gets or sets the image alternative text.</summary>
    public string AltText { get; set; } = string.Empty;

    /// <summary>Gets or sets whether the image is decorative, so assistive technology skips it. Not supported with <see cref="Vml"/>.</summary>
    public bool Decorative { get; set; }
    /// <summary>Gets or sets an external image hyperlink.</summary>
    public Uri? Hyperlink { get; set; }
    /// <summary>Gets or sets an optional displayed width limit.</summary>
    public OfficeLength? MaxWidth { get; set; }
    /// <summary>Gets or sets the image paragraph's alignment.</summary>
    public OfficeAlignment? Alignment { get; set; }

    /// <summary>Gets or sets the network, size and time limits used when <c>AddImageAsync</c> downloads a remote image.</summary>
    public OfficeRemoteLoadOptions? RemoteImageOptions { get; set; }

    /// <summary>Gets or sets whether to embed legacy VML markup instead of DrawingML.</summary>
    public bool Vml { get; set; }

    internal WordImageOptions Clone() => (WordImageOptions)MemberwiseClone();

    internal WordImage Apply(WordImage image) {
        if (AltTextTitle != null) image.AltTextTitle = AltTextTitle;
        if (Decorative) image.Decorative = true;
        if (Hyperlink != null) image.Hyperlink = Hyperlink;
        if (MaxWidth.HasValue) image.SetMaxWidth(MaxWidth.Value);
        if (Alignment.HasValue) image.Paragraph.Alignment = Alignment;
        return image;
    }
}
