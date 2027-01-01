namespace OfficeIMO.Pdf;

internal enum PdfFloatClearance { None, Left, Right, All }

public sealed partial class PdfTextRun {
    /// <summary>Whether the run supplies the descent of its paragraph line box.</summary>
    /// <remarks>Numbering labels supply ascent only; glyph painting retains their complete font metrics.</remarks>
    internal bool ContributesLineBoxDescent { get; set; } = true;

    /// <summary>Whether an empty run retains font metrics without adding ink or text advance.</summary>
    /// <remarks>Used for the paragraph mark of an empty numbered paragraph.</remarks>
    internal bool IsLineBoxStrut { get; set; }

    /// <summary>Vertical offset of the glyphs from the line's baseline, in points; positive raises them.</summary>
    /// <remarks>Imported superscript and subscript text carries its own size and offset; the line box ignores the offset.</remarks>
    internal double BaselineShift {
        get => _rare?.BaselineShift ?? 0D;
        set { if (_rare != null || value != 0D) EditRare().BaselineShift = value; }
    }

    /// <summary>For a line break, the side on which the next line must start clear of floating objects.</summary>
    internal PdfFloatClearance FloatClearance {
        get => _rare?.FloatClearance ?? PdfFloatClearance.None;
        set { if (_rare != null || value != PdfFloatClearance.None) EditRare().FloatClearance = value; }
    }

    /// <summary>Automatic hyphenation of imported text, or null to keep its words whole.</summary>
    internal PdfTextHyphenation? Hyphenation {
        get => _rare?.Hyphenation;
        set { if (_rare != null || value != null) EditRare().Hyphenation = value; }
    }

    /// <summary>Where the words of imported text may end a line, or null for the usual rules of the document's text layout.</summary>
    internal PdfTextLineBreakRules? LineBreakRules {
        get => _rare?.LineBreakRules;
        set { if (_rare != null || value != null) EditRare().LineBreakRules = value; }
    }

    /// <summary>The directions that imported text states for itself and its paragraph, or null to read them from its characters.</summary>
    internal PdfTextEmbedding? Embedding {
        get => _rare?.Embedding;
        set { if (_rare != null || value != null) EditRare().Embedding = value; }
    }

    /// <summary>Whether the paragraph's layout adds this run to the text it holds, as it does a list marker or the number of a note.</summary>
    internal bool IsLabel {
        get => _rare?.IsLabel == true;
        set { if (_rare != null || value) EditRare().IsLabel = value; }
    }

    /// <summary>The box, outline and shadow of the text, or null for plain text.</summary>
    internal PdfRunEffects? Effects {
        get => _rare?.Effects;
        set { if (_rare != null || value != null) EditRare().Effects = value; }
    }

    /// <summary>The line box of imported superscript, subscript or small-capital text that is set at its reduced size.</summary>
    internal PdfScriptLineBox ScriptLineBox {
        get => _rare?.ScriptLineBox ?? default;
        set { if (_rare != null || value != default) EditRare().ScriptLineBox = value; }
    }

    /// <summary>Copies this run as baseline text at an explicit size, raised or lowered by <paramref name="baselineShift"/>.</summary>
    internal PdfTextRun WithScriptGeometry(double fontSize, double baselineShift) {
        PdfTextRun copy = CopyRunFormattingTo(new PdfTextRun(Text, Bold, Underline, Color, Italic, Strikethrough,
            global::OfficeIMO.OfficeLength.Points(fontSize), StandardFont, LinkUri, LinkContents, OfficeTextBaseline.Normal,
            LinkDestinationName, TabLeader, TabAlignment, BackgroundColor, FontFamily, UnderlineStyle, StrikethroughStyle, DecorationColor));
        // A raised or lowered run keeps its own offset on top of the script offset.
        copy.BaselineShift = BaselineShift + baselineShift;
        copy.ScriptLineBox = ScriptLineBox with { FontSize = ScriptLineBox.FontSize > 0D ? ScriptLineBox.FontSize : FontSize?.ToPoints() ?? 0D, Rise = baselineShift };
        return copy;
    }
}

/// <summary>
/// The stated directions of imported text. Neighbouring runs of one direction are ordered on their own and take their place in
/// the paragraph as a whole.
/// </summary>
internal readonly record struct PdfTextEmbedding(bool RightToLeft, bool ParagraphRightToLeft);

/// <summary>How imported superscript, subscript, small-capital or shadowed text takes part in its line.</summary>
/// <param name="FontSize">The stated size of the text, or 0 for ordinary text. Word-processor line boxes measure script text at
/// this size, so a line set only in it keeps its baseline. <see cref="double.Epsilon"/> marks a glyph that adds no height, such as
/// a fallback glyph of a numbering label.</param>
/// <param name="Rise">The part of the run's baseline shift that comes from the script itself and does not make the line taller.</param>
internal readonly record struct PdfScriptLineBox(double FontSize, double Rise) {
    /// <summary>How far an effect of the text, such as its shadow, makes the font's line box reach up.</summary>
    internal double EffectAbove { get; init; }

    /// <summary>How far an effect of the text makes the font's line box reach down.</summary>
    internal double EffectBelow { get; init; }

    /// <summary>The least room of the line above its baseline, for text without a stated line spacing. Word-processor line boxes
    /// have exactly this room, whatever font stands in for the text's own.</summary>
    internal double LineAbove { get; init; }

    /// <summary>The same for the room below the baseline.</summary>
    internal double LineBelow { get; init; }

    /// <summary>Whether the line box leaves out the leading an East Asian font adds.</summary>
    internal bool OmitsEastAsianLeading { get; init; }

    internal PdfScriptLineBox WithEffectReach(string text, double above, double below) =>
        string.IsNullOrWhiteSpace(text) ? this with { EffectAbove = 0D, EffectBelow = 0D } : this with { EffectAbove = above, EffectBelow = below };
}
