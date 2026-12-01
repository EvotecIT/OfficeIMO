using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using OfficeIMO.OpenXml.Internal;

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
public sealed class WordStyle {
    private readonly WordDocument _document;
    private readonly OfficeXmlNode _node;

    internal static readonly OfficeXmlChildOrder StyleOrder = WordXml.ChildOrder(W, "name", "aliases", "basedOn", "next", "link",
        "autoRedefine", "hidden", "uiPriority", "semiHidden", "unhideWhenUsed", "qFormat", "locked", "personal",
        "personalCompose", "personalReply", "rsid", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr");
    private static readonly OfficeXmlChildOrder NumberingOrder = WordXml.ChildOrder(W, "ilvl", "numId", "numberingChange", "ins");

    internal WordStyle(WordDocument document, OfficeXmlNode node) {
        _document = document;
        _node = document.TrackRetainedNode(node);
    }

    internal OfficeXmlNode Node => _document.ReadRetainedNode(_node);

    internal WordDocument Document => _document;

    /// <summary>Gets the identifier that paragraphs, runs and tables store to use this style.</summary>
    public string StyleId => Node.WAttr("styleId") ?? string.Empty;

    /// <summary>Gets the kind of content this style formats.</summary>
    public WordStyleType Type => Node.WAttr("type") switch {
        "character" => WordStyleType.Character,
        "table" => WordStyleType.Table,
        "numbering" => WordStyleType.Numbering,
        _ => WordStyleType.Paragraph
    };

    /// <summary>Gets or sets the style name shown in Word. Names are unique within a document, ignoring case.</summary>
    public string Name {
        get => Node.WChild("name").WVal() ?? StyleId;
        set {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            EnsureEditable();
            WordStyle? existing = _document.Styles.FindByName(value);
            if (existing != null && existing.Node != Node)
                throw new ArgumentException($"The document already has a style named '{value}'.", nameof(value));
            WriteNamedValue(Node, "name", value, StyleOrder);
            _document.InvalidateBuiltInStyleIndex();
        }
    }

    /// <summary>Gets or sets the identifier of the style this style inherits from.</summary>
    /// <exception cref="ArgumentException">The base style would make this style inherit from itself.</exception>
    public string? BasedOnStyleId {
        get => Node.WChild("basedOn").WVal();
        set {
            EnsureEditable();
            if (string.IsNullOrWhiteSpace(value)) {
                Node.WChild("basedOn").RemoveKeepingLeadingMarkup();
                return;
            }
            // A loaded document can already contain a cycle elsewhere in the chain, so stop at the first repeat.
            var visited = new HashSet<string>(StringComparer.Ordinal);
            for (string? current = value; current != null && visited.Add(current); current = _document.Styles.FindById(current)?.BasedOnStyleId) {
                if (string.Equals(current, StyleId, StringComparison.Ordinal))
                    throw new ArgumentException($"Basing '{StyleId}' on '{value}' would make it inherit from itself.", nameof(value));
            }
            WriteNamedValue(Node, "basedOn", value, StyleOrder);
        }
    }

    /// <summary>Gets or sets the identifier of the paragraph style Word uses for the next paragraph.</summary>
    public string? NextStyleId {
        get => Node.WChild("next").WVal();
        set {
            EnsureEditable();
            WriteNamedValue(Node, "next", string.IsNullOrWhiteSpace(value) ? null : value, StyleOrder);
        }
    }

    /// <summary>
    /// Gets or sets the identifier of the linked style: the character style paired with a paragraph style, or the
    /// paragraph style paired with a character style.
    /// </summary>
    public string? LinkedStyleId {
        get => Node.WChild("link").WVal();
        set {
            EnsureEditable();
            WriteNamedValue(Node, "link", string.IsNullOrWhiteSpace(value) ? null : value, StyleOrder);
        }
    }

    /// <summary>
    /// Gets or sets whether this is the default style of its type, used by content that names no style.
    /// Making a style the default clears the flag on the previous default of the same type.
    /// </summary>
    public bool IsDefault {
        get => WordXml.ParseOnOff(Node.WAttr("default")) == true;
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
    public bool IsCustom => WordXml.ParseOnOff(Node.WAttr("customStyle")) == true;

    /// <summary>Gets or sets whether Word shows the style in the Styles gallery.</summary>
    public bool IsPrimary {
        get => Node.WChild("qFormat").Exists;
        set {
            EnsureEditable();
            if (value) ReplaceProperty(Node, "qFormat", StyleOrder);
            else Node.WChild("qFormat").RemoveKeepingLeadingMarkup();
        }
    }

    // Run formatting ---------------------------------------------------------------------------------------------

    /// <summary>Gets or sets the font family. Reading a theme font returns the family the document theme names.</summary>
    /// <remarks>Setting a family writes it for every script and replaces a theme font selection.</remarks>
    public string? FontFamily {
        get {
            OfficeXmlNode fonts = ReadRun().WChild("rFonts");
            string? literal = fonts.WAttr("ascii") ?? fonts.WAttr("hAnsi");
            return ReadThemeFont(fonts) is { } role ? _document.Theme.GetFont(role) ?? literal : literal;
        }
        set {
            OfficeXmlNode run = EnsureRun();
            RemoveChildren(run, "rFonts");
            if (string.IsNullOrWhiteSpace(value)) { PruneRun(); return; }
            WordThemeDefaults.SetLiteralFonts(ReplaceProperty(run, "rFonts", WRPrView.Order), value!);
        }
    }

    /// <summary>Gets or sets which theme font the style uses, so the text follows changes to the document theme.</summary>
    public WordThemeFont? ThemeFont {
        get => ReadThemeFont(ReadRun().WChild("rFonts"));
        set {
            OfficeXmlNode run = EnsureRun();
            RemoveChildren(run, "rFonts");
            if (!value.HasValue) { PruneRun(); return; }
            string role = value.Value == WordThemeFont.Major ? "major" : "minor";
            string? family = _document.Theme.GetFont(value.Value);
            OfficeXmlNode fonts = ReplaceProperty(run, "rFonts", WRPrView.Order);
            fonts.SetAttribute(W, "asciiTheme", role + "HAnsi");
            fonts.SetAttribute(W, "hAnsiTheme", role + "HAnsi");
            fonts.SetAttribute(W, "eastAsiaTheme", role + "EastAsia");
            fonts.SetAttribute(W, "cstheme", role + "Bidi");
            if (family != null) {
                fonts.SetAttribute(W, "ascii", family);
                fonts.SetAttribute(W, "hAnsi", family);
            }
        }
    }

    /// <summary>Gets or sets the font size, rounded to Word's half-point precision.</summary>
    public OfficeLength? FontSize {
        get => OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(ReadRun().WChild("sz").WVal(), NumberStyles.Number, CultureInfo.InvariantCulture, out double halfPoints)
            ? OfficeLength.Points(halfPoints / 2d) : null;
        set {
            OfficeXmlNode run = EnsureRun();
            string? size = value?.ToHalfPoints().ToString(CultureInfo.InvariantCulture);
            WriteRunValue(run, "sz", size);
            WriteRunValue(run, "szCs", size);
            PruneRun();
        }
    }

    /// <summary>Gets or sets the text colour. A theme colour reads as its current value in the document theme.</summary>
    /// <remarks>Setting an RGB colour replaces a theme colour selection. Automatic colour reads as <see langword="null"/>.</remarks>
    public OfficeColor? Color {
        get => Helpers.ParseNativeColor(WordRunFormatting.ResolveColorHex(ReadRun().WChild("color"), _document));
        set => SetRunValue("color", value?.ToRgbHex());
    }

    /// <summary>Gets or sets the theme colour of the text, so it follows changes to the document theme.</summary>
    public WordThemeColor? ThemeColor {
        get {
            string? token = ReadRun().WChild("color").WAttr("themeColor");
            return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordThemeColor color), color, token);
        }
        set {
            OfficeXmlNode run = EnsureRun();
            RemoveChildren(run, "color");
            if (!value.HasValue) { PruneRun(); return; }
            OfficeXmlNode color = ReplaceProperty(run, "color", WRPrView.Order);
            color.SetAttribute(W, "themeColor", value.Value.ToOpenXmlToken());
            color.SetAttribute(W, "val", WordRunFormatting.ResolveColorHex(color, _document) ?? "auto");
        }
    }

    /// <summary>Gets or sets bold text.</summary>
    public bool? Bold {
        get => ReadRun().WChild("b").OnOff();
        set => SetRunOnOff("b", "bCs", value);
    }

    /// <summary>Gets or sets italic text.</summary>
    public bool? Italic {
        get => ReadRun().WChild("i").OnOff();
        set => SetRunOnOff("i", "iCs", value);
    }

    /// <summary>Gets or sets the underline.</summary>
    public WordUnderlineStyle? Underline {
        get {
            string? token = ReadRun().WChild("u").WVal();
            return token == null ? null : WordXmlEdits.Token(WordUnderlineStyleTokens.TryParse(token, out WordUnderlineStyle underline), underline, token);
        }
        set => SetRunValue("u", value.HasValue ? WordUnderlineStyleTokens.ToToken(value.Value) : null);
    }

    /// <summary>Gets or sets single strikethrough.</summary>
    public bool? Strikethrough {
        get => ReadRun().WChild("strike").OnOff();
        set => SetRunOnOff("strike", null, value);
    }

    /// <summary>Gets or sets capitalization: all capitals, small capitals, or explicitly neither.</summary>
    public WordCapsStyle? CapsStyle {
        get {
            OfficeXmlNode run = ReadRun();
            bool? caps = run.WChild("caps").OnOff();
            bool? smallCaps = run.WChild("smallCaps").OnOff();
            if (caps == true) return WordCapsStyle.Caps;
            if (smallCaps == true) return WordCapsStyle.SmallCaps;
            return caps.HasValue || smallCaps.HasValue ? WordCapsStyle.None : null;
        }
        set {
            OfficeXmlNode run = EnsureRun();
            WriteOnOff(run, "caps", value.HasValue ? value == WordCapsStyle.Caps : null, WRPrView.Order);
            WriteOnOff(run, "smallCaps", value.HasValue ? value == WordCapsStyle.SmallCaps : null, WRPrView.Order);
            PruneRun();
        }
    }

    /// <summary>Gets or sets the highlight colour.</summary>
    public WordHighlightColor? Highlight {
        get {
            string? token = ReadRun().WChild("highlight").WVal();
            return token == null ? null : WordXmlEdits.Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordHighlightColor color), color, token);
        }
        set => SetRunValue("highlight", value?.ToOpenXmlToken());
    }

    // Paragraph formatting ---------------------------------------------------------------------------------------

    /// <summary>Gets or sets paragraph alignment.</summary>
    public WordParagraphAlignment? ParagraphAlignment {
        get {
            string? token = ReadParagraph().WChild("jc").WVal();
            return token == null ? null : WordXmlEdits.Token(WordParagraphAlignmentTokens.TryParse(token, out WordParagraphAlignment alignment), alignment, token);
        }
        set {
            WriteNamedValue(EnsureParagraph(), "jc", value.HasValue ? WordParagraphAlignmentTokens.ToToken(value.Value) : null, WPPrView.Order);
            PruneParagraph();
        }
    }

    /// <summary>Gets or sets the indentation before the text (left in left-to-right paragraphs).</summary>
    public OfficeLength? IndentationBefore {
        get => ReadTwips(ReadParagraph().WChild("ind").WAttr("left"));
        set => SetParagraphLength("ind", "left", value);
    }

    /// <summary>Gets or sets the indentation after the text (right in left-to-right paragraphs).</summary>
    public OfficeLength? IndentationAfter {
        get => ReadTwips(ReadParagraph().WChild("ind").WAttr("right"));
        set => SetParagraphLength("ind", "right", value);
    }

    /// <summary>Gets or sets the first-line indentation. Setting it removes a hanging indentation.</summary>
    public OfficeLength? IndentationFirstLine {
        get => ReadTwips(ReadParagraph().WChild("ind").WAttr("firstLine"));
        set => SetParagraphLength("ind", "firstLine", value, "hanging");
    }

    /// <summary>Gets or sets the hanging indentation. Setting it removes a first-line indentation.</summary>
    public OfficeLength? IndentationHanging {
        get => ReadTwips(ReadParagraph().WChild("ind").WAttr("hanging"));
        set => SetParagraphLength("ind", "hanging", value, "firstLine");
    }

    /// <summary>Gets or sets the spacing before the paragraph.</summary>
    public OfficeLength? LineSpacingBefore {
        get => ReadTwips(ReadParagraph().WChild("spacing").WAttr("before"));
        set => SetParagraphLength("spacing", "before", value);
    }

    /// <summary>Gets or sets the spacing after the paragraph.</summary>
    public OfficeLength? LineSpacingAfter {
        get => ReadTwips(ReadParagraph().WChild("spacing").WAttr("after"));
        set => SetParagraphLength("spacing", "after", value);
    }

    /// <summary>Gets or sets line spacing as a multiple, an exact height or a minimum height.</summary>
    public WordLineSpacing? LineSpacing {
        get {
            OfficeXmlNode spacing = ReadParagraph().WChild("spacing");
            return WordLineSpacing.Read(spacing.WAttr("line"), spacing.WAttr("lineRule"));
        }
        set {
            OfficeXmlNode spacing = GetOrAddProperty(EnsureParagraph(), "spacing", WPPrView.Order);
            SetAttribute(spacing, "line", value?.ToNativeValue().ToString(CultureInfo.InvariantCulture));
            SetAttribute(spacing, "lineRule", value?.Rule.ToOpenXmlToken());
            PruneParagraph();
        }
    }

    /// <summary>Gets or sets whether paragraphs start on a new page.</summary>
    public bool? PageBreakBefore {
        get => ReadParagraph().WChild("pageBreakBefore").OnOff();
        set => SetParagraphOnOff("pageBreakBefore", value);
    }

    /// <summary>Gets or sets whether paragraphs stay on the same page as the next paragraph.</summary>
    public bool? KeepWithNext {
        get => ReadParagraph().WChild("keepNext").OnOff();
        set => SetParagraphOnOff("keepNext", value);
    }

    /// <summary>Gets or sets whether all lines of a paragraph stay on one page.</summary>
    public bool? KeepLinesTogether {
        get => ReadParagraph().WChild("keepLines").OnOff();
        set => SetParagraphOnOff("keepLines", value);
    }

    /// <summary>Gets or sets widow and orphan control.</summary>
    public bool? AvoidWidowAndOrphan {
        get => ReadParagraph().WChild("widowControl").OnOff();
        set => SetParagraphOnOff("widowControl", value);
    }

    /// <summary>Gets or sets whether spacing between paragraphs of this style is suppressed.</summary>
    public bool? ContextualSpacing {
        get => ReadParagraph().WChild("contextualSpacing").OnOff();
        set => SetParagraphOnOff("contextualSpacing", value);
    }

    /// <summary>Gets or sets whether line numbers are suppressed for paragraphs of this style.</summary>
    public bool? SuppressLineNumbers {
        get => ReadParagraph().WChild("suppressLineNumbers").OnOff();
        set => SetParagraphOnOff("suppressLineNumbers", value);
    }

    /// <summary>Gets or sets whether automatic hyphenation is suppressed for paragraphs of this style.</summary>
    public bool? SuppressAutoHyphens {
        get => ReadParagraph().WChild("suppressAutoHyphens").OnOff();
        set => SetParagraphOnOff("suppressAutoHyphens", value);
    }

    /// <summary>Gets or sets whether the indents before and after the text are used as inside and outside indents.</summary>
    public bool? MirrorIndents {
        get => ReadParagraph().WChild("mirrorIndents").OnOff();
        set => SetParagraphOnOff("mirrorIndents", value);
    }

    /// <summary>Gets or sets the outline level: 0-8 for heading levels 1-9, or 9 for body text.</summary>
    public int? OutlineLevel {
        get => ReadParagraph().WChild("outlineLvl").WInt32("val");
        set {
            if (value is < 0 or > 9) throw new ArgumentOutOfRangeException(nameof(value), "Outline level must be between 0 and 9.");
            WriteNamedValue(EnsureParagraph(), "outlineLvl", value?.ToString(CultureInfo.InvariantCulture), WPPrView.Order);
            PruneParagraph();
        }
    }

    /// <summary>Gets or sets the paragraph background colour.</summary>
    public OfficeColor? ShadingFillColor {
        get => Helpers.ParseNativeColor(WordRunFormatting.ResolveShadingFillColorHex(ReadParagraph().WChild("shd"), _document));
        set {
            OfficeXmlNode paragraph = EnsureParagraph();
            if (value.HasValue) {
                OfficeXmlNode shading = ReplaceProperty(paragraph, "shd", WPPrView.Order, "clear");
                shading.SetAttribute(W, "color", "auto");
                shading.SetAttribute(W, "fill", value.Value.ToRgbHex());
            } else {
                paragraph.WChild("shd").RemoveKeepingLeadingMarkup();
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
                ReadParagraph,
                createOrReplace => {
                    EnsureEditable();
                    return createOrReplace ? GetOrAddProperty(Node, "pPr", StyleOrder) : ReadParagraph();
                });
        }
    }

    /// <summary>Gets the list that numbers paragraphs using this style, or <see langword="null"/>.</summary>
    public WordList? List => ReadParagraph().WChild("numPr").WChild("numId").WInt32("val") is int id && id > 0
        ? new WordList(_document, id) : null;

    /// <summary>Gets the list level that numbers paragraphs using this style, or <see langword="null"/>.</summary>
    public int? ListLevel {
        get {
            OfficeXmlNode numbering = ReadParagraph().WChild("numPr");
            if (numbering.WChild("numId").IsNone) return null;
            return numbering.WChild("ilvl").WInt32("val") ?? 0;
        }
    }

    /// <summary>Numbers paragraphs that use this style with a level of a list, or removes the numbering.</summary>
    /// <param name="list">The list to number with, or <see langword="null"/> to remove numbering.</param>
    /// <param name="level">The zero-based list level.</param>
    /// <returns>This style.</returns>
    public WordStyle SetList(WordList? list, int level = 0) {
        if (level is < 0 or > 8) throw new ArgumentOutOfRangeException(nameof(level), "List level must be between 0 and 8.");
        OfficeXmlNode paragraph = EnsureParagraph();
        if (list == null) {
            paragraph.WChild("numPr").RemoveKeepingLeadingMarkup();
        } else {
            OfficeXmlNode numbering = ReplaceProperty(paragraph, "numPr", WPPrView.Order);
            if (level > 0) WriteNamedValue(numbering, "ilvl", level.ToString(CultureInfo.InvariantCulture), NumberingOrder);
            WriteNamedValue(numbering, "numId", list.NumberId.ToString(CultureInfo.InvariantCulture), NumberingOrder);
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
    public WordStyle SetTableBorders(WordBorderStyle style, OfficeLength size, OfficeColor color) {
        if (Type != WordStyleType.Table) throw new InvalidOperationException($"'{StyleId}' is not a table style.");
        EnsureEditable();
        uint width = WordBorderLengths.ToSize(size) ?? 0;
        OfficeXmlNode table = GetOrAddProperty(Node, "tblPr", StyleOrder);
        RemoveChildren(table, "tblBorders");
        if (style != WordBorderStyle.None) {
            string token = style.ToOpenXmlToken();
            string hex = color.ToRgbHex();
            string sizeText = width.ToString(CultureInfo.InvariantCulture);
            OfficeXmlNode borders = ReplaceProperty(table, "tblBorders", WTblPrView.Order);
            foreach (string name in new[] { "top", "left", "bottom", "right", "insideH", "insideV" }) {
                OfficeXmlNode border = borders.Append(borders.CreateElement(W, name));
                border.SetAttribute(W, "val", token);
                border.SetAttribute(W, "sz", sizeText);
                border.SetAttribute(W, "space", "0");
                border.SetAttribute(W, "color", hex);
            }
        }
        return this;
    }

    // Shared plumbing --------------------------------------------------------------------------------------------

    internal void EnsureEditable() {
        if (_document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
        if (_document.FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document's styles cannot be changed.");
        if (Node.Parent.IsNone) throw new InvalidOperationException($"The style '{StyleId}' was removed from the document.");
        _document.MarkStyleDefinitionsEdited();
    }

    private OfficeXmlNode ReadRun() => Node.WChild("rPr");

    private OfficeXmlNode EnsureRun() {
        if (Type == WordStyleType.Numbering) throw new InvalidOperationException($"Numbering style '{StyleId}' has no text formatting.");
        EnsureEditable();
        return GetOrAddProperty(Node, "rPr", StyleOrder);
    }

    private void PruneRun() {
        OfficeXmlNode run = ReadRun();
        if (IsEmptyProperty(run)) run.RemoveKeepingLeadingMarkup();
    }

    private void SetRunOnOff(string name, string? complex, bool? value) {
        OfficeXmlNode run = EnsureRun();
        WriteOnOff(run, name, value, WRPrView.Order);
        if (complex != null) WriteOnOff(run, complex, value, WRPrView.Order);
        PruneRun();
    }

    private void SetRunValue(string name, string? value) {
        WriteRunValue(EnsureRun(), name, value);
        PruneRun();
    }

    private static void WriteRunValue(OfficeXmlNode run, string name, string? value) {
        RemoveChildren(run, name);
        if (value != null) ReplaceProperty(run, name, WRPrView.Order, value);
    }

    private OfficeXmlNode ReadParagraph() => Node.WChild("pPr");

    private void RequireParagraphFormatting() {
        if (Type is WordStyleType.Character or WordStyleType.Numbering)
            throw new InvalidOperationException($"'{StyleId}' is a {Type.ToString().ToLowerInvariant()} style and has no paragraph formatting.");
    }

    private OfficeXmlNode EnsureParagraph() {
        RequireParagraphFormatting();
        EnsureEditable();
        return GetOrAddProperty(Node, "pPr", StyleOrder);
    }

    private void PruneParagraph() {
        OfficeXmlNode paragraph = ReadParagraph();
        if (paragraph.IsNone) return;
        foreach (string name in new[] { "ind", "spacing" }) {
            OfficeXmlNode child = paragraph.WChild(name);
            if (IsEmptyProperty(child)) child.RemoveKeepingLeadingMarkup();
        }
        if (IsEmptyProperty(paragraph)) paragraph.RemoveKeepingLeadingMarkup();
    }

    private void SetParagraphOnOff(string name, bool? value) {
        WriteOnOff(EnsureParagraph(), name, value, WPPrView.Order);
        PruneParagraph();
    }

    private void SetParagraphLength(string name, string attribute, OfficeLength? value, string? mutuallyExclusive = null) {
        OfficeXmlNode properties = GetOrAddProperty(EnsureParagraph(), name, WPPrView.Order);
        SetAttribute(properties, attribute, Twips(value));
        if (value.HasValue && mutuallyExclusive != null) properties.RemoveAttribute(W, mutuallyExclusive);
        PruneParagraph();
    }

    private static void WriteOnOff(OfficeXmlNode root, string name, bool? value, OfficeXmlChildOrder order) {
        RemoveChildren(root, name);
        if (!value.HasValue) return;
        OfficeXmlNode flag = ReplaceProperty(root, name, order);
        if (!value.Value) flag.SetAttribute(W, "val", "false");
    }

    private static void WriteNamedValue(OfficeXmlNode root, string name, string? value, OfficeXmlChildOrder order) {
        if (value == null) root.WChild(name).RemoveKeepingLeadingMarkup();
        else ReplaceProperty(root, name, order, value);
    }

    private static void SetAttribute(OfficeXmlNode node, string name, string? value) {
        if (value == null) node.RemoveAttribute(W, name);
        else node.SetAttribute(W, name, value);
    }

    private static void RemoveChildren(OfficeXmlNode root, string name) {
        foreach (OfficeXmlNode node in root.ModelChildren(name).ToArray()) node.RemoveKeepingLeadingMarkup();
    }

    private static bool IsEmptyProperty(OfficeXmlNode node) =>
        node.Exists && node.FirstChild.IsNone && !WordXmlNodes.AnyAttribute(node, static (_, _, _) => true) &&
        !WordXml.HasInlineAnnotations(node);

    private static OfficeXmlNode GetOrAddProperty(OfficeXmlNode parent, string name, OfficeXmlChildOrder order) {
        OfficeXmlNode node = parent.WChild(name);
        return node.Exists ? node : InsertProperty(parent, parent.CreateElement(W, name), order);
    }

    private static OfficeXmlNode ReplaceProperty(OfficeXmlNode parent, string name, OfficeXmlChildOrder order, string? value = null) {
        OfficeXmlNode old = parent.WChild(name);
        OfficeXmlNode replacement = parent.CreateElement(W, name);
        if (value != null) replacement.SetAttribute(W, "val", value);
        if (old.IsNone) return InsertProperty(parent, replacement, order);
        OfficeXmlNode inserted = parent.InsertBefore(replacement, old);
        old.RemoveKeepingLeadingMarkup();
        return inserted;
    }

    private static OfficeXmlNode InsertProperty(OfficeXmlNode parent, OfficeXmlNode child, OfficeXmlChildOrder order) {
        int rank = order.RankOf(child.NamespaceId, child.LocalName);
        OfficeXmlNode trailingMarkup = default;
        foreach (OfficeXmlNode sibling in parent.Elements()) {
            int siblingRank = order.RankOf(sibling.NamespaceId, sibling.LocalName);
            if (siblingRank > rank) return parent.InsertBefore(child, sibling);
            if (siblingRank >= 0) trailingMarkup = default;
            else if (trailingMarkup.IsNone) trailingMarkup = sibling;
        }
        return parent.InsertBefore(child, trailingMarkup);
    }

    private static WordThemeFont? ReadThemeFont(OfficeXmlNode fonts) {
        string? token = fonts.WAttr("asciiTheme") ?? fonts.WAttr("hAnsiTheme");
        if (token == null) return null;
        if (token.StartsWith("major", StringComparison.Ordinal)) return WordThemeFont.Major;
        if (token.StartsWith("minor", StringComparison.Ordinal)) return WordThemeFont.Minor;
        return null;
    }

    private static OfficeLength? ReadTwips(string? value) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips)
            ? OfficeLength.Emus((long)twips * 635) : null;

    private static string? Twips(OfficeLength? value) =>
        value.HasValue ? checked((int)Math.Round((double)value.Value.ToTwips(), MidpointRounding.AwayFromZero)).ToString(CultureInfo.InvariantCulture) : null;

    /// <inheritdoc />
    public override string ToString() => StyleId;
}
