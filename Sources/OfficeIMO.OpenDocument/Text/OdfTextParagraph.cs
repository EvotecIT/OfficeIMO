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
    /// <summary>Native horizontal alignment token, such as start, center, end, or justify.</summary>
    public string? TextAlign { get => Styles.Select(s => s.TextAlign).FirstOrDefault(v => v != null); set => EnsureStyle().TextAlign = value; }
    /// <summary>Native writing-mode token, such as lr-tb or rl-tb.</summary>
    public string? WritingMode { get => Styles.Select(s => s.WritingMode).FirstOrDefault(v => v != null); set => EnsureStyle().WritingMode = value; }
    /// <summary>Effective paragraph line spacing.</summary>
    public OfficeLineSpacing? LineSpacing { get => Resolve(s => s.LineSpacing); set => EnsureStyle().LineSpacing = value; }
    internal OdfLength? MarginLeftValue => Resolve(s => s.MarginLeftValue);
    /// <summary>Effective left paragraph margin.</summary>
    public OfficeLength? MarginLeft { get => OdfLength.ToOfficeLength(Resolve(s => s.MarginLeftValue)); set => EnsureStyle().MarginLeft = value; }
    internal OdfLength? MarginRightValue => Resolve(s => s.MarginRightValue);
    /// <summary>Effective right paragraph margin.</summary>
    public OfficeLength? MarginRight { get => OdfLength.ToOfficeLength(Resolve(s => s.MarginRightValue)); set => EnsureStyle().MarginRight = value; }
    internal OdfLength? MarginTopValue => Resolve(s => s.MarginTopValue);
    /// <summary>Effective top paragraph margin.</summary>
    public OfficeLength? MarginTop { get => OdfLength.ToOfficeLength(Resolve(s => s.MarginTopValue)); set => EnsureStyle().MarginTop = value; }
    internal OdfLength? MarginBottomValue => Resolve(s => s.MarginBottomValue);
    /// <summary>Effective bottom paragraph margin.</summary>
    public OfficeLength? MarginBottom { get => OdfLength.ToOfficeLength(Resolve(s => s.MarginBottomValue)); set => EnsureStyle().MarginBottom = value; }
}
