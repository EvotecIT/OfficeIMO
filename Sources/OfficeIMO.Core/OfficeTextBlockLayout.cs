namespace OfficeIMO.Drawing;

/// <summary>
/// Represents a measured multi-line text block produced by the shared text layout engine.
/// </summary>
public sealed class OfficeTextBlockLayout {
    /// <summary>
    /// Creates a measured text block.
    /// </summary>
    /// <param name="lines">Measured text lines.</param>
    /// <param name="fontSize">Resolved font size used for measurement.</param>
    /// <param name="lineHeight">Resolved line height.</param>
    /// <param name="width">Measured block width.</param>
    /// <param name="height">Measured block height.</param>
    /// <param name="clipped">Whether the block was clipped or ellipsized to fit a requested bound.</param>
    public OfficeTextBlockLayout(IReadOnlyList<OfficeTextLine> lines, double fontSize, double lineHeight, double width, double height, bool clipped = false) {
        Lines = lines ?? new[] { new OfficeTextLine(string.Empty, 0D) };
        FontSize = fontSize;
        LineHeight = lineHeight;
        Width = width;
        Height = height;
        Clipped = clipped;
    }

    /// <summary>Measured text lines.</summary>
    public IReadOnlyList<OfficeTextLine> Lines { get; }

    /// <summary>Resolved font size used for measurement.</summary>
    public double FontSize { get; }

    /// <summary>Resolved line height.</summary>
    public double LineHeight { get; }

    /// <summary>Measured block width.</summary>
    public double Width { get; }

    /// <summary>Measured block height.</summary>
    public double Height { get; }

    /// <summary>Whether the block was clipped or ellipsized to fit a requested bound.</summary>
    public bool Clipped { get; }

    // Keeps ink above the nominal baseline box inside a fitted frame.
    internal double ContentOffsetY { get; set; }

    /// <summary>The same lines in the pixels of an image, so that its text breaks and stands as in the document at every size.</summary>
    internal OfficeTextBlockLayout Scale(double scale) {
        if (scale == 1D) return this;
        var lines = new OfficeTextLine[Lines.Count];
        for (int i = 0; i < lines.Length; i++) lines[i] = new OfficeTextLine(Lines[i].Text, Lines[i].Width * scale, Lines[i].OffsetX * scale);
        return new OfficeTextBlockLayout(lines, FontSize * scale, LineHeight * scale, Width * scale, Height * scale, Clipped) {
            ContentOffsetY = ContentOffsetY * scale
        };
    }
}
