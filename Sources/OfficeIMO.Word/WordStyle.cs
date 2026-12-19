using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word;

/// <summary>Identifies the kind of content a Word style formats.</summary>
public enum WordStyleType {
    /// <summary>Formats whole paragraphs, including their text.</summary>
    Paragraph,
    /// <summary>Formats runs of text inside a paragraph.</summary>
    Character,
    /// <summary>Formats tables, their regions and their text.</summary>
    Table,
    /// <summary>Names a list definition.</summary>
    Numbering
}

/// <summary>Selects which theme font a style uses.</summary>
public enum WordThemeFont {
    /// <summary>The theme's major (headings) font.</summary>
    Major,
    /// <summary>The theme's minor (body) font.</summary>
    Minor
}

/// <summary>
/// A style defined in a <see cref="WordDocument"/>. Reading and setting its properties works directly on the
/// document's style definition, so every paragraph, run or table that uses the style follows the change.
/// </summary>
/// <remarks>
/// Formatting properties return the value declared by this style, not the effective value inherited from its
/// base style or the document defaults. A <see langword="null"/> value inherits; assigning <see langword="null"/>
/// removes the declaration.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed partial class WordStyle {
    private const int W = OfficeXmlNamespaces.WordprocessingML;

    private readonly WordDocument _document;

    internal WordStyle(WordDocument document, OfficeXmlNode node) {
        _document = document;
        _node = document.TrackRetainedNode(node);
    }

    /// <summary>The style definition (<c>w:style</c>).</summary>
    private readonly OfficeXmlNode _node;
    internal OfficeXmlNode Node => _document.ReadRetainedNode(_node);

    internal WordDocument Document => _document;

    /// <summary>Gets the identifier that paragraphs, runs and tables store to use this style.</summary>
    public string StyleId => Node.WAttr("styleId") ?? string.Empty;

    /// <summary>Gets the kind of content this style formats.</summary>
    public WordStyleType Type => ReadType(Node);

    /// <summary>Gets or sets the style name shown in Word. Names are unique within a document, ignoring case.</summary>
    public string Name {
        get => Node.ModelChild("name").WVal() ?? StyleId;
        set {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            EnsureEditable();
            WordStyle? existing = _document.Styles.FindByName(value);
            if (existing != null && existing.Node != Node)
                throw new ArgumentException($"The document already has a style named '{value}'.", nameof(value));
            WordXmlEdits.ReplaceChild(Node, "name", StyleOrder, value);
            _document.InvalidateBuiltInStyleIndex();
        }
    }

    /// <summary>Gets or sets the identifier of the style this style inherits from.</summary>
    /// <exception cref="ArgumentException">The base style would make this style inherit from itself.</exception>
    public string? BasedOnStyleId {
        get => Node.ModelChild("basedOn").WVal();
        set {
            EnsureEditable();
            if (string.IsNullOrWhiteSpace(value)) {
                WordXmlEdits.RemoveChild(Node, "basedOn");
                return;
            }
            // A loaded document can already contain a cycle elsewhere in the chain, so stop at the first repeat.
            var visited = new HashSet<string>(StringComparer.Ordinal);
            for (string? current = value; current != null && visited.Add(current); current = _document.Styles.FindById(current)?.BasedOnStyleId) {
                if (string.Equals(current, StyleId, StringComparison.Ordinal))
                    throw new ArgumentException($"Basing '{StyleId}' on '{value}' would make it inherit from itself.", nameof(value));
            }
            WordXmlEdits.ReplaceChild(Node, "basedOn", StyleOrder, value!);
        }
    }

    /// <summary>Gets or sets the identifier of the paragraph style Word uses for the next paragraph.</summary>
    public string? NextStyleId {
        get => Node.ModelChild("next").WVal();
        set {
            EnsureEditable();
            SetValueChild("next", value);
        }
    }

    /// <summary>
    /// Gets or sets the identifier of the linked style: the character style paired with a paragraph style, or the
    /// paragraph style paired with a character style.
    /// </summary>
    public string? LinkedStyleId {
        get => Node.ModelChild("link").WVal();
        set {
            EnsureEditable();
            SetValueChild("link", value);
        }
    }

    /// <summary>
    /// Gets or sets whether this is the default style of its type, used by content that names no style.
    /// Making a style the default clears the flag on the previous default of the same type.
    /// </summary>
    public bool IsDefault {
        get => ParseOnOff(Node.WAttr("default")) ?? false;
        set {
            EnsureEditable();
            if (value) {
                foreach (WordStyle other in _document.Styles.Where(style => style.Type == Type && style.IsDefault))
                    other.Node.RemoveAttribute(W, "default");
                Node.SetAttribute(W, "default", "true");
            } else {
                Node.RemoveAttribute(W, "default");
            }
        }
    }

    /// <summary>Gets whether the style was defined by a user or application rather than being built into Word.</summary>
    public bool IsCustom => ParseOnOff(Node.WAttr("customStyle")) ?? false;

    /// <summary>Gets or sets whether Word shows the style in the Styles gallery.</summary>
    public bool IsPrimary {
        get => Node.ModelChild("qFormat").Exists;
        set {
            EnsureEditable();
            if (value) WordXmlEdits.ReplaceChild(Node, "qFormat", StyleOrder);
            else WordXmlEdits.RemoveChild(Node, "qFormat");
        }
    }

    // Run formatting ---------------------------------------------------------------------------------------------

    /// <summary>Gets or sets the font family. Reading a theme font returns the family the document theme names.</summary>
    /// <remarks>Setting a family writes it for every script and replaces a theme font selection.</remarks>
    public string? FontFamily {
        get {
            OfficeXmlNode fonts = ReadRun().ModelChild("rFonts");
            if (fonts.IsNone) return null;
            string? literal = fonts.WAttr("ascii") ?? fonts.WAttr("hAnsi");
            if (fonts.WAttr("asciiTheme") == null && fonts.WAttr("hAnsiTheme") == null) return literal;
            return ReadThemeFont(fonts) is { } role ? _document.Theme.GetFont(role) ?? literal : literal;
        }
        set {
            OfficeXmlNode run = EnsureRun();
            run.RemoveChildren(W, "rFonts");
            if (string.IsNullOrWhiteSpace(value)) { PruneRun(); return; }
            OfficeXmlNode fonts = run.CreateElement(W, "rFonts");
            fonts.SetAttribute(W, "ascii", value);
            fonts.SetAttribute(W, "hAnsi", value);
            fonts.SetAttribute(W, "eastAsia", value);
            fonts.SetAttribute(W, "cs", value);
            run.InsertOrdered(fonts, WRPrView.Order);
        }
    }

    /// <summary>Gets or sets which theme font the style uses, so the text follows changes to the document theme.</summary>
    public WordThemeFont? ThemeFont {
        get => ReadThemeFont(ReadRun().ModelChild("rFonts"));
        set {
            OfficeXmlNode run = EnsureRun();
            run.RemoveChildren(W, "rFonts");
            if (!value.HasValue) { PruneRun(); return; }
            bool major = value.Value == WordThemeFont.Major;
            string? family = _document.Theme.GetFont(value.Value);
            OfficeXmlNode fonts = run.CreateElement(W, "rFonts");
            // Literal families are what applications without theme support display.
            fonts.SetAttribute(W, "ascii", family);
            fonts.SetAttribute(W, "hAnsi", family);
            fonts.SetAttribute(W, "asciiTheme", major ? "majorHAnsi" : "minorHAnsi");
            fonts.SetAttribute(W, "hAnsiTheme", major ? "majorHAnsi" : "minorHAnsi");
            fonts.SetAttribute(W, "eastAsiaTheme", major ? "majorEastAsia" : "minorEastAsia");
            fonts.SetAttribute(W, "cstheme", major ? "majorBidi" : "minorBidi");
            run.InsertOrdered(fonts, WRPrView.Order);
        }
    }

    /// <summary>Gets or sets the font size, rounded to Word's half-point precision.</summary>
    public OfficeLength? FontSize {
        get => OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(ReadRun().ModelChild("sz").WVal(), NumberStyles.Number, CultureInfo.InvariantCulture, out double halfPoints)
            ? OfficeLength.Points(halfPoints / 2d) : null;
        set {
            OfficeXmlNode run = EnsureRun();
            run.RemoveChildren(W, "sz");
            run.RemoveChildren(W, "szCs");
            if (!value.HasValue) { PruneRun(); return; }
            string size = value.Value.ToHalfPoints().ToString(CultureInfo.InvariantCulture);
            AddValue(run, "sz", size, WRPrView.Order);
            AddValue(run, "szCs", size, WRPrView.Order);
        }
    }

    /// <summary>Gets or sets the text colour. A theme colour reads as its current value in the document theme.</summary>
    /// <remarks>Setting a theme colour keeps the text linked to the theme; setting an RGB colour replaces that selection. Automatic colour reads as <see langword="null"/>.</remarks>
    public OfficeColor? Color {
        get => Helpers.ParseNativeColor(WordRunFormatting.ResolveColorHex(ReadRun().ModelChild("color"), _document));
        set {
            WordNativeColor native = WordNativeColor.From(value, _document);
            OfficeXmlNode run = EnsureRun();
            run.RemoveChildren(W, "color");
            if (native.Rgb is not { } rgb) { PruneRun(); return; }
            native.WriteTo(WordXmlEdits.ReplaceChild(run, "color", WRPrView.Order, rgb), "val");
        }
    }

    /// <summary>Gets or sets the theme colour role of the text, so it follows changes to the document theme.</summary>
    public OfficeColorRole? ThemeColor {
        get => ThemeColorToken is { } color ? WordTextFormattingMaps.ToOffice(color) : null;
        set => ThemeColorToken = value == null ? null : WordTextFormattingMaps.ToWord(value.Value);
    }

    internal WordThemeColor? ThemeColorToken {
        get {
            string? token = ReadRun().ModelChild("color").WAttr("themeColor");
            return token == null ? null
                : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordThemeColor color), color, token);
        }
        set {
            OfficeXmlNode run = EnsureRun();
            run.RemoveChildren(W, "color");
            if (!value.HasValue) { PruneRun(); return; }
            OfficeXmlNode color = run.CreateElement(W, "color");
            color.SetAttribute(W, "themeColor", value.Value.ToOpenXmlToken());
            color.SetAttribute(W, "val", WordRunFormatting.ResolveColorHex(color, _document) ?? "auto");
            run.InsertOrdered(color, WRPrView.Order);
        }
    }

    /// <summary>Gets or sets bold text.</summary>
    public bool? Bold {
        get => ReadOnOff(ReadRun().ModelChild("b"));
        set => SetRunOnOff("b", "bCs", value);
    }

    /// <summary>Gets or sets italic text.</summary>
    public bool? Italic {
        get => ReadOnOff(ReadRun().ModelChild("i"));
        set => SetRunOnOff("i", "iCs", value);
    }

    /// <summary>Gets or sets whether text is underlined; <see langword="null"/> leaves it to the base style.
    /// Setting <see langword="true"/> keeps an existing underline style or writes a single underline.</summary>
    public bool? Underline {
        get => UnderlineToken is { } style ? style != WordUnderlineStyle.None : null;
        set => UnderlineToken = value == null ? null
            : value.Value ? (UnderlineToken is { } style && style != WordUnderlineStyle.None ? style : WordUnderlineStyle.Single) : WordUnderlineStyle.None;
    }

    /// <summary>Gets or sets the underline style; <see langword="null"/> leaves it to the base style.</summary>
    public OfficeTextDecorationStyle? UnderlineStyle {
        get => UnderlineToken is { } style ? WordTextFormattingMaps.ToOffice(style) : null;
        set => UnderlineToken = value == null ? null : WordTextFormattingMaps.ToWord(value.Value);
    }

    internal WordUnderlineStyle? UnderlineToken {
        get {
            OfficeXmlNode underline = ReadRun().ModelChild("u");
            string? token = underline.WVal();
            return token == null ? null : WordXmlEdits.Token(WordUnderlineStyleTokens.TryParse(token, out WordUnderlineStyle style), style, token);
        }
        set {
            OfficeXmlNode run = EnsureRun();
            run.RemoveChildren(W, "u");
            if (!value.HasValue) { PruneRun(); return; }
            AddValue(run, "u", WordUnderlineStyleTokens.ToToken(value.Value), WRPrView.Order);
        }
    }

    /// <summary>Gets or sets single strikethrough.</summary>
    public bool? Strikethrough {
        get => ReadOnOff(ReadRun().ModelChild("strike"));
        set => SetRunOnOff("strike", null, value);
    }

    /// <summary>Gets or sets capitalization: all capitals, small capitals, or explicitly neither.</summary>
    public OfficeCapitalization? Capitalization {
        get => CapsStyle is { } caps ? WordTextFormattingMaps.ToOffice(caps) : null;
        set => CapsStyle = value == null ? null : WordTextFormattingMaps.ToWord(value.Value);
    }

    internal WordCapsStyle? CapsStyle {
        get {
            OfficeXmlNode run = ReadRun();
            bool? caps = ReadOnOff(run.ModelChild("caps"));
            bool? smallCaps = ReadOnOff(run.ModelChild("smallCaps"));
            if (caps == true) return WordCapsStyle.Caps;
            if (smallCaps == true) return WordCapsStyle.SmallCaps;
            return caps.HasValue || smallCaps.HasValue ? WordCapsStyle.None : null;
        }
        set {
            OfficeXmlNode run = EnsureRun();
            run.RemoveChildren(W, "caps");
            run.RemoveChildren(W, "smallCaps");
            if (!value.HasValue) { PruneRun(); return; }
            AddOnOff(run, "caps", value.Value == WordCapsStyle.Caps, WRPrView.Order);
            AddOnOff(run, "smallCaps", value.Value == WordCapsStyle.SmallCaps, WRPrView.Order);
        }
    }

    /// <summary>Gets or sets the highlight colour.</summary>
    public WordHighlightColor? Highlight {
        get {
            string? token = ReadRun().ModelChild("highlight").WVal();
            return token == null ? null
                : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordHighlightColor color), color, token);
        }
        set {
            OfficeXmlNode run = EnsureRun();
            run.RemoveChildren(W, "highlight");
            if (!value.HasValue) { PruneRun(); return; }
            AddValue(run, "highlight", value.Value.ToOpenXmlToken(), WRPrView.Order);
        }
    }

    // Paragraph formatting ---------------------------------------------------------------------------------------

    /// <summary>Gets or sets paragraph alignment.</summary>
    public OfficeAlignment? Alignment {
        get => Justification is { } justification ? WordTextFormattingMaps.ToOffice(justification) : null;
        set => Justification = value == null ? null : WordTextFormattingMaps.ToWord(value.Value, null);
    }

    internal WordParagraphAlignment? Justification {
        get {
            string? token = ReadParagraph().ModelChild("jc").WVal();
            return token == null ? null
                : WordXmlEdits.Token(WordParagraphAlignmentTokens.TryParse(token, out WordParagraphAlignment alignment), alignment, token);
        }
        set {
            OfficeXmlNode paragraph = EnsureParagraph();
            if (value.HasValue) WordXmlEdits.ReplaceChild(paragraph, "jc", WPPrView.Order, WordParagraphAlignmentTokens.ToToken(value.Value));
            else WordXmlEdits.RemoveChild(paragraph, "jc");
            PruneParagraph();
        }
    }

    /// <summary>Gets or sets the indentation before the text (left in left-to-right paragraphs).</summary>
    public OfficeLength? IndentStart {
        get => ReadTwips(ReadParagraph().ModelChild("ind").WAttr("left"));
        set => SetIndentation(indentation => indentation.SetAttribute(W, "left", Twips(value)));
    }

    /// <summary>Gets or sets the indentation after the text (right in left-to-right paragraphs).</summary>
    public OfficeLength? IndentEnd {
        get => ReadTwips(ReadParagraph().ModelChild("ind").WAttr("right"));
        set => SetIndentation(indentation => indentation.SetAttribute(W, "right", Twips(value)));
    }

    /// <summary>Gets or sets the first-line indentation. Setting it removes a hanging indentation.</summary>
    public OfficeLength? FirstLineIndent {
        get => ReadTwips(ReadParagraph().ModelChild("ind").WAttr("firstLine"));
        set => SetIndentation(indentation => {
            indentation.SetAttribute(W, "firstLine", Twips(value));
            if (value.HasValue) indentation.RemoveAttribute(W, "hanging");
        });
    }

    /// <summary>Gets or sets the hanging indentation. Setting it removes a first-line indentation.</summary>
    public OfficeLength? HangingIndent {
        get => ReadTwips(ReadParagraph().ModelChild("ind").WAttr("hanging"));
        set => SetIndentation(indentation => {
            indentation.SetAttribute(W, "hanging", Twips(value));
            if (value.HasValue) indentation.RemoveAttribute(W, "firstLine");
        });
    }

    /// <summary>Gets or sets the spacing before the paragraph.</summary>
    public OfficeLength? SpacingBefore {
        get => ReadTwips(ReadParagraph().ModelChild("spacing").WAttr("before"));
        set => SetSpacing(spacing => spacing.SetAttribute(W, "before", Twips(value)));
    }

    /// <summary>Gets or sets the spacing after the paragraph.</summary>
    public OfficeLength? SpacingAfter {
        get => ReadTwips(ReadParagraph().ModelChild("spacing").WAttr("after"));
        set => SetSpacing(spacing => spacing.SetAttribute(W, "after", Twips(value)));
    }

    /// <summary>Gets or sets line spacing as a multiple, an exact height or a minimum height.</summary>
    public OfficeLineSpacing? LineSpacing {
        get {
            OfficeXmlNode spacing = ReadParagraph().ModelChild("spacing");
            return WordLineSpacing.Read(spacing.WAttr("line"), spacing.WAttr("lineRule"));
        }
        set => SetSpacing(spacing => {
            spacing.SetAttribute(W, "line", value?.ToNativeValue().ToString(CultureInfo.InvariantCulture));
            spacing.SetAttribute(W, "lineRule", value?.Rule.ToOpenXmlToken());
        });
    }

    /// <summary>Gets or sets whether paragraphs start on a new page.</summary>
    public bool? PageBreakBefore {
        get => ReadOnOff(ReadParagraph().ModelChild("pageBreakBefore"));
        set => SetParagraphOnOff("pageBreakBefore", value);
    }

    /// <summary>Gets or sets whether paragraphs stay on the same page as the next paragraph.</summary>
    public bool? KeepWithNext {
        get => ReadOnOff(ReadParagraph().ModelChild("keepNext"));
        set => SetParagraphOnOff("keepNext", value);
    }

    /// <summary>Gets or sets whether all lines of a paragraph stay on one page.</summary>
    public bool? KeepLinesTogether {
        get => ReadOnOff(ReadParagraph().ModelChild("keepLines"));
        set => SetParagraphOnOff("keepLines", value);
    }

    /// <summary>Gets or sets widow and orphan control.</summary>
    public bool? AvoidWidowAndOrphan {
        get => ReadOnOff(ReadParagraph().ModelChild("widowControl"));
        set => SetParagraphOnOff("widowControl", value);
    }

    /// <summary>Gets or sets whether spacing between paragraphs of this style is suppressed.</summary>
    public bool? ContextualSpacing {
        get => ReadOnOff(ReadParagraph().ModelChild("contextualSpacing"));
        set => SetParagraphOnOff("contextualSpacing", value);
    }

    /// <summary>Gets or sets whether line numbers are suppressed for paragraphs of this style.</summary>
    public bool? SuppressLineNumbers {
        get => ReadOnOff(ReadParagraph().ModelChild("suppressLineNumbers"));
        set => SetParagraphOnOff("suppressLineNumbers", value);
    }

    /// <summary>Gets or sets whether automatic hyphenation is suppressed for paragraphs of this style.</summary>
    public bool? SuppressAutoHyphens {
        get => ReadOnOff(ReadParagraph().ModelChild("suppressAutoHyphens"));
        set => SetParagraphOnOff("suppressAutoHyphens", value);
    }

    /// <summary>Gets or sets whether the indents before and after the text are used as inside and outside indents.</summary>
    public bool? MirrorIndents {
        get => ReadOnOff(ReadParagraph().ModelChild("mirrorIndents"));
        set => SetParagraphOnOff("mirrorIndents", value);
    }

    /// <summary>Gets or sets the outline level: 0-8 for heading levels 1-9, or 9 for body text.</summary>
    public int? OutlineLevel {
        get => ParseInt32(ReadParagraph().ModelChild("outlineLvl").WVal());
        set {
            if (value is < 0 or > 9) throw new ArgumentOutOfRangeException(nameof(value), "Outline level must be between 0 and 9.");
            OfficeXmlNode paragraph = EnsureParagraph();
            if (value.HasValue) WordXmlEdits.ReplaceChild(paragraph, "outlineLvl", WPPrView.Order, value.Value.ToString(CultureInfo.InvariantCulture));
            else WordXmlEdits.RemoveChild(paragraph, "outlineLvl");
            PruneParagraph();
        }
    }

    /// <summary>Gets or sets the paragraph background colour.</summary>
    public OfficeColor? ParagraphFillColor {
        get => Helpers.ParseNativeColor(WordRunFormatting.ResolveShadingFillColorHex(ReadParagraph().ModelChild("shd"), _document));
        set {
            WordNativeColor native = WordNativeColor.From(value, _document);
            OfficeXmlNode paragraph = EnsureParagraph();
            if (value.HasValue) {
                OfficeXmlNode shading = WordXmlEdits.ReplaceChild(paragraph, "shd", WPPrView.Order, "clear");
                shading.SetAttribute(W, "color", "auto");
                native.WriteTo(shading, "fill");
            } else {
                WordXmlEdits.RemoveChild(paragraph, "shd");
            }
            PruneParagraph();
        }
    }

    /// <summary>Gets the paragraph borders declared by this style.</summary>
    /// <exception cref="InvalidOperationException">The style is a character or numbering style.</exception>
    public WordParagraphBorders Borders {
        get {
            RequireParagraphFormatting();
            return new WordParagraphBorders(
                _document,
                ReadParagraph,
                createOrReplace => {
                    if (createOrReplace) return EnsureParagraph();
                    EnsureEditable();
                    return ReadParagraph();
                });
        }
    }

    /// <summary>Gets the list that numbers paragraphs using this style, or <see langword="null"/>.</summary>
    public WordList? List => ParseInt32(ReadParagraph().ModelChild("numPr").ModelChild("numId").WVal()) is int id && id > 0
        ? new WordList(_document, id) : null;

    /// <summary>Gets the list level that numbers paragraphs using this style, or <see langword="null"/>.</summary>
    public int? ListLevel {
        get {
            OfficeXmlNode numbering = ReadParagraph().ModelChild("numPr");
            if (numbering.ModelChild("numId").IsNone) return null;
            return ParseInt32(numbering.ModelChild("ilvl").WVal()) ?? 0;
        }
    }

    /// <summary>Numbers paragraphs that use this style with a level of a list, or removes the numbering.</summary>
    /// <param name="list">The list to number with, or <see langword="null"/> to remove numbering.</param>
    /// <param name="level">The zero-based list level.</param>
    /// <returns>This style.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal WordStyle SetList(WordList? list, int level = 0) {
        if (level is < 0 or > 8) throw new ArgumentOutOfRangeException(nameof(level), "List level must be between 0 and 8.");
        OfficeXmlNode paragraph = EnsureParagraph();
        if (list == null) {
            WordXmlEdits.RemoveChild(paragraph, "numPr");
        } else {
            OfficeXmlNode numbering = WordXmlEdits.ReplaceChild(paragraph, "numPr", WPPrView.Order);
            if (level > 0) AddValue(numbering, "ilvl", level.ToString(CultureInfo.InvariantCulture), NumberingOrder);
            AddValue(numbering, "numId", list.NumberId.ToString(CultureInfo.InvariantCulture), NumberingOrder);
        }
        PruneParagraph();
        return this;
    }

    // Table formatting -------------------------------------------------------------------------------------------

    /// <summary>Gets the formatting this table style applies to one region of a table.</summary>
    /// <param name="region">The table region.</param>
    /// <exception cref="InvalidOperationException">The style is not a table style.</exception>
    public WordTableStyleRegionFormat GetTableRegion(WordTableStyleRegion region) {
        if (Type != WordStyleType.Table) throw new InvalidOperationException($"'{StyleId}' is not a table style.");
        return new WordTableStyleRegionFormat(this, region);
    }

    /// <summary>Sets the outside and inside borders that this table style draws around and between cells.</summary>
    /// <param name="style">The border line style; <see cref="WordBorderStyle.None"/> removes the borders.</param>
    /// <param name="size">The border width, rounded to an eighth of a point.</param>
    /// <param name="color">The border colour.</param>
    /// <returns>This style.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal WordStyle SetTableBorders(WordBorderStyle style, OfficeLength size, OfficeColor color) {
        if (Type != WordStyleType.Table) throw new InvalidOperationException($"'{StyleId}' is not a table style.");
        EnsureEditable();
        uint width = WordBorderLengths.ToSize(size) ?? 0;
        WordNativeColor native = WordNativeColor.From(color, _document);
        OfficeXmlNode table = Node.GetOrAddChild(W, "tblPr", StyleOrder);
        table.RemoveChildren(W, "tblBorders");
        if (style != WordBorderStyle.None) {
            string value = style.ToOpenXmlToken();
            OfficeXmlNode borders = table.CreateElement(W, "tblBorders");
            foreach (string edge in TableBorderEdges) {
                OfficeXmlNode border = borders.Append(borders.CreateElement(W, edge));
                border.SetAttribute(W, "val", value);
                native.WriteTo(border, "color");
                border.SetAttribute(W, "sz", width.ToString(CultureInfo.InvariantCulture));
                border.SetAttribute(W, "space", "0");
            }
            table.InsertOrdered(borders, TablePropertiesOrder);
        }
        return this;
    }

    // Shared plumbing --------------------------------------------------------------------------------------------

    private static readonly string[] TableBorderEdges = { "top", "left", "bottom", "right", "insideH", "insideV" };

    private static readonly OfficeXmlChildOrder NumberingOrder = ChildOrder(W, "ilvl", "numId", "numberingChange", "ins");

    internal static WordStyleType ReadType(OfficeXmlNode style) => style.WAttr("type") switch {
        "character" => WordStyleType.Character,
        "table" => WordStyleType.Table,
        "numbering" => WordStyleType.Numbering,
        _ => WordStyleType.Paragraph
    };

    internal void EnsureEditable() {
        if (_document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
        if (_document.FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document's styles cannot be changed.");
        if (Node.Parent.IsNone) throw new InvalidOperationException($"The style '{StyleId}' was removed from the document.");
        _document.MarkStyleDefinitionsEdited();
    }

    private void SetValueChild(string localName, string? value) {
        if (string.IsNullOrWhiteSpace(value)) WordXmlEdits.RemoveChild(Node, localName);
        else WordXmlEdits.ReplaceChild(Node, localName, StyleOrder, value!);
    }

    private OfficeXmlNode ReadRun() => Node.ModelChild("rPr");

    private OfficeXmlNode EnsureRun() {
        if (Type == WordStyleType.Numbering) throw new InvalidOperationException($"Numbering style '{StyleId}' has no text formatting.");
        EnsureEditable();
        return EnsureStyleProperty("rPr");
    }

    private void PruneRun() {
        OfficeXmlNode run = ReadRun();
        if (run.Exists && !run.HasChildren() && !run.HasAttributes && !WordXml.HasInlineAnnotations(run))
            run.RemoveKeepingLeadingMarkup();
    }

    private void SetRunOnOff(string localName, string? complexScriptName, bool? value) {
        OfficeXmlNode run = EnsureRun();
        run.RemoveChildren(W, localName, keepLeadingMarkup: true);
        if (complexScriptName != null) run.RemoveChildren(W, complexScriptName, keepLeadingMarkup: true);
        if (!value.HasValue) { PruneRun(); return; }
        AddOnOff(run, localName, value.Value, WRPrView.Order);
        if (complexScriptName != null) AddOnOff(run, complexScriptName, value.Value, WRPrView.Order);
    }

    private OfficeXmlNode ReadParagraph() => Node.ModelChild("pPr");

    private void RequireParagraphFormatting() {
        if (Type is WordStyleType.Character or WordStyleType.Numbering)
            throw new InvalidOperationException($"'{StyleId}' is a {Type.ToString().ToLowerInvariant()} style and has no paragraph formatting.");
    }

    private OfficeXmlNode EnsureParagraph() {
        RequireParagraphFormatting();
        EnsureEditable();
        return EnsureStyleProperty("pPr");
    }

    private OfficeXmlNode EnsureStyleProperty(string localName) {
        OfficeXmlNode style = Node;
        OfficeXmlNode property = style.ModelChild(localName);
        return property.Exists
            ? property
            : WordXmlEdits.InsertOrderedPreservingExtensions(style, style.CreateElement(W, localName), StyleOrder);
    }

    private void PruneParagraph() {
        OfficeXmlNode paragraph = ReadParagraph();
        if (paragraph.IsNone) return;
        if (paragraph.ModelChild("ind") is { Exists: true, HasAttributes: false } indentation) indentation.Remove();
        if (paragraph.ModelChild("spacing") is { Exists: true, HasAttributes: false } spacing) spacing.Remove();
        if (!paragraph.HasChildren()) paragraph.Remove();
    }

    private void SetParagraphOnOff(string localName, bool? value) {
        OfficeXmlNode paragraph = EnsureParagraph();
        paragraph.RemoveChildren(W, localName);
        if (value.HasValue) AddOnOff(paragraph, localName, value.Value, WPPrView.Order);
        PruneParagraph();
    }

    private void SetIndentation(Action<OfficeXmlNode> change) {
        change(EnsureParagraph().GetOrAddChild(W, "ind", WPPrView.Order));
        PruneParagraph();
    }

    private void SetSpacing(Action<OfficeXmlNode> change) {
        change(EnsureParagraph().GetOrAddChild(W, "spacing", WPPrView.Order));
        PruneParagraph();
    }

    private static void AddValue(OfficeXmlNode parent, string localName, string value, OfficeXmlChildOrder order) {
        OfficeXmlNode child = parent.CreateElement(W, localName);
        child.SetAttribute(W, "val", value);
        parent.InsertOrdered(child, order);
    }

    // An enabled flag is written without a value and a disabled one as w:val="false", as 3.x wrote them.
    private static void AddOnOff(OfficeXmlNode parent, string localName, bool value, OfficeXmlChildOrder order) {
        OfficeXmlNode child = parent.CreateElement(W, localName);
        if (!value) child.SetAttribute(W, "val", "false");
        parent.InsertOrdered(child, order);
    }

    private static WordThemeFont? ReadThemeFont(OfficeXmlNode fonts) {
        string? token = fonts.WAttr("asciiTheme") ?? fonts.WAttr("hAnsiTheme");
        if (token == null) return null;
        if (token.StartsWith("major", StringComparison.Ordinal)) return WordThemeFont.Major;
        if (token.StartsWith("minor", StringComparison.Ordinal)) return WordThemeFont.Minor;
        return null;
    }

    internal static bool? ReadOnOff(OfficeXmlNode value) => value.OnOff();

    private static OfficeLength? ReadTwips(string? value) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips)
            ? OfficeLength.Emus((long)twips * 635) : null;

    private static string? Twips(OfficeLength? value) =>
        value.HasValue ? checked((int)Math.Round((double)value.Value.ToTwips(), MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture) : null;

    /// <inheritdoc />
    public override string ToString() => StyleId;
}
