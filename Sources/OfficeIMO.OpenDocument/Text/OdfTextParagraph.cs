namespace OfficeIMO.OpenDocument;

/// <summary>A native paragraph or heading in Draw text content.</summary>
public sealed partial class OdfTextParagraph : OdfTextContent {
    /// <summary>Appends native text and returns this paragraph.</summary>
    public new OdfTextParagraph AddText(string text) { base.AddText(text); return this; }
    /// <summary>Transforms stored text and returns the same native receiver.</summary>
    public new OdfTextParagraph TransformTextCase(OfficeIMO.Drawing.OfficeTextCase textCase, System.Globalization.CultureInfo? culture = null) { base.TransformTextCase(textCase, culture); return this; }

    internal OdfTextParagraph(OdfDocument document, XElement element, XElement graphic) : base(document, element, graphic, OdfStyleFamily.Paragraph) { }
    /// <summary>Whether this element is a heading.</summary>
    public bool IsHeading => Element.Name == OdfNamespaces.Text + "h";
    /// <summary>Effective horizontal paragraph alignment, or null for unspecified or unmapped native tokens.</summary>
    public OfficeAlignment? Alignment {
        get => OdfAlignment.ParseAlignment(AlignmentToken);
        set {
            string? token = OdfAlignment.FormatAlignment(value);
            EnsureStyle().TextAlign = token;
        }
    }

    internal string? AlignmentToken => Styles.Select(s => s.TextAlign).FirstOrDefault(v => v != null);
    /// <summary>Native writing-mode token, such as lr-tb or rl-tb.</summary>
    public string? WritingMode { get => Styles.Select(s => s.WritingMode).FirstOrDefault(v => v != null); set => EnsureStyle().WritingMode = value; }
    /// <summary>Effective paragraph line spacing.</summary>
    public OfficeLineSpacing? LineSpacing { get => Resolve(s => s.LineSpacing); set => EnsureStyle().LineSpacing = value; }
    internal OdfLength? MarginLeftValue => Resolve(s => s.MarginLeftValue);
    /// <summary>Effective paragraph start (left) indentation.</summary>
    public OfficeLength? IndentStart { get => OdfLength.ToOfficeLength(Resolve(s => s.MarginLeftValue)); set => EnsureStyle().IndentStart = value; }
    internal OdfLength? MarginRightValue => Resolve(s => s.MarginRightValue);
    /// <summary>Effective paragraph end (right) indentation.</summary>
    public OfficeLength? IndentEnd { get => OdfLength.ToOfficeLength(Resolve(s => s.MarginRightValue)); set => EnsureStyle().IndentEnd = value; }
    internal OdfLength? MarginTopValue => Resolve(s => s.MarginTopValue);
    /// <summary>Effective spacing before the paragraph.</summary>
    public OfficeLength? SpacingBefore { get => OdfLength.ToOfficeLength(Resolve(s => s.MarginTopValue)); set => EnsureStyle().SpacingBefore = value; }
    internal OdfLength? MarginBottomValue => Resolve(s => s.MarginBottomValue);
    /// <summary>Effective spacing after the paragraph.</summary>
    public OfficeLength? SpacingAfter { get => OdfLength.ToOfficeLength(Resolve(s => s.MarginBottomValue)); set => EnsureStyle().SpacingAfter = value; }
    /// <summary>Effective first-line indentation.</summary>
    public OfficeLength? FirstLineIndent { get => OdfLength.ToOfficeLength(Resolve(s => s.TextIndentValue)); set => EnsureStyle().FirstLineIndent = value; }
}
