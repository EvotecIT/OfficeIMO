namespace OfficeIMO.Pdf;

public sealed partial class PdfTextRun {
    /// <summary>
    /// Opaque marker whose laid-out rectangles each page records in unscaled page coordinates,
    /// so a host can connect page decorations, such as comment balloons, to the text.
    /// </summary>
    internal string? LayoutAnchor {
        get => _rare?.LayoutAnchor;
        private set { if (_rare != null || value != null) EditRare().LayoutAnchor = value; }
    }

    /// <summary>Returns a copy of this run that records its laid-out rectangles under <paramref name="anchor"/>.</summary>
    internal PdfTextRun WithLayoutAnchor(string? anchor) {
        if (string.Equals(LayoutAnchor, anchor, StringComparison.Ordinal)) return this;
        var copy = (PdfTextRun)MemberwiseClone();
        copy.LayoutAnchor = anchor;
        return copy;
    }

    /// <summary>Returns a copy drawn at <paramref name="factor"/> times its font size, for text shown at a reduced zoom.</summary>
    internal PdfTextRun WithScaledFontSize(double factor, global::OfficeIMO.OfficeLength fallbackFontSize) {
        var copy = (PdfTextRun)MemberwiseClone();
        copy.FontSize = global::OfficeIMO.OfficeLength.Points((FontSize ?? fallbackFontSize).ToPoints() * factor);
        copy.CharacterSpacing = global::OfficeIMO.OfficeLength.Points(CharacterSpacing.ToPoints() * factor);
        copy.BaselineShift = BaselineShift * factor;
        copy.ScriptLineBox = new PdfScriptLineBox(ScriptLineBox.FontSize * factor, ScriptLineBox.Rise * factor);
        return copy;
    }
}
