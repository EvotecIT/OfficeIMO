using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    private static readonly char[] NativeLiteralControls = { '\t', '\r', '\n', '\u00AD' };

    // Normalize once on the writable snapshot. Header fields can rebuild their
    // runs on each page. Keep xml:space and structural tabs and breaks intact.
    // Only w:softHyphen is an optional hyphen: Word draws one typed as text wherever it stands.
    private static void NormalizeNativeLiteralText(WordDocument snapshot, CancellationToken cancellationToken) {
        NormalizeStory(snapshot.BodyNode());
        foreach (OfficeXmlNode story in snapshot.HeaderFooterRootNodes()) NormalizeStory(story);
        NormalizeStory(snapshot.FootnotesNode());
        NormalizeStory(snapshot.EndnotesNode());

        void NormalizeStory(OfficeXmlNode root) {
            if (root.IsNone) return;
            foreach (OfficeXmlNode text in root.DescendantElements()) {
                if (!text.IsW("t") && !text.IsW("delText")) continue;
                cancellationToken.ThrowIfCancellationRequested();
                if (text.Elements().Any()) continue;
                string value = text.InnerText;
                if (value.IndexOfAny(NativeLiteralControls) >= 0)
                    text.SetInnerText(NormalizeNativeDirectText(value).Replace('\u00AD', '\u2011'));
            }
        }
    }

    private const string NativeCheckedBoxGlyph = "☒";
    private const string NativeUncheckedBoxGlyph = "☐";

    /// <summary>
    /// The text Word draws for a legacy FORMCHECKBOX or FORMDROPDOWN field, whose state lives in
    /// <c>w:ffData</c>, whatever result the field stores; or <see langword="null"/> when the state cannot be
    /// shown or the stored result goes on in another paragraph.
    /// </summary>
    private static string? GetNativeLegacyFormFieldText(OfficeXmlNode fieldBegin) {
        if (!fieldBegin.IsW("fldChar") || fieldBegin.WAttr("fldCharType") != "begin") return null;
        OfficeXmlNode data = fieldBegin.WChild("ffData");
        if (data.IsNone || HasNativeResultBeyondParagraph(fieldBegin)) return null;

        OfficeXmlNode checkBox = data.WChild("checkBox");
        if (checkBox.Exists) {
            OfficeXmlNode state = checkBox.WChild("checked");
            if (state.IsNone) state = checkBox.WChild("default");
            return state.OnOff() == true ? NativeCheckedBoxGlyph : NativeUncheckedBoxGlyph;
        }

        OfficeXmlNode list = data.WChild("ddList");
        if (list.IsNone) return null;
        List<string> entries = list.WElements("listEntry").Select(entry => entry.WAttr("val") ?? string.Empty).ToList();
        int selected = WordXml.ParseInt32(list.WChild("result").WAttr("val")) ??
            WordXml.ParseInt32(list.WChild("default").WAttr("val")) ?? 0;
        return selected >= 0 && selected < entries.Count && entries[selected].Length > 0 ? entries[selected] : null;
    }

    /// <summary>
    /// Text the PDF draws that the source holds only as markup (mapped symbols and legacy form
    /// field states), so font fallback can cover its characters.
    /// </summary>
    private static string GetNativeGeneratedInlineText(WordDocument document) {
        var text = new System.Text.StringBuilder();
        foreach (OfficeXmlNode root in EnumerateNativeRevisionRoots(document)) {
            foreach (OfficeXmlNode element in root.DescendantElements()) {
                if (element.IsW("sym")) {
                    if (TryMapNativeSymbol(element, out string symbol)) text.Append(symbol);
                } else if (element.IsW("fldChar") && GetNativeLegacyFormFieldText(element) is string state) {
                    text.Append(state);
                }
            }
        }
        return text.ToString();
    }

    private static bool IsNativeRenderedLegacyFormField(OfficeXmlNode fieldBegin) =>
        GetNativeLegacyFormFieldText(fieldBegin) != null;

    // The state is the only content made for a run that holds field marks; other views keep the children they show.
    private static bool IsNativeFormFieldState(WordParagraph run) =>
        run.VisibleRunNode.Exists && run.VisibleRunSourceChildren == null && run.RunNode().WElements("fldChar").Any(IsNativeRenderedLegacyFormField);

    // A result that goes on in the next paragraph is drawn as it is stored. Marks that a tracked change removed count only where it is shown.
    private static bool HasNativeResultBeyondParagraph(OfficeXmlNode fieldBegin) {
        bool separated = false;
        int depth = 0;
        foreach (OfficeXmlNode mark in fieldBegin.Ancestor(WordXml.W, "p").DescendantElements().Where(node => node.IsW("fldChar")).SkipWhile(node => node != fieldBegin)) {
            if (!ShowsNativeRevisionMarkup && (mark.Ancestor(WordXml.W, "del").Exists || mark.Ancestor(WordXml.W, "moveFrom").Exists)) continue;
            string? type = mark.WAttr("fldCharType");
            if (type == "begin") depth++;
            else if (type == "separate" && depth == 1) separated = true;
            else if (type == "end" && --depth == 0) return false;
        }
        return separated;
    }

    /// <summary>
    /// Adds what a run with marks or the stored result of legacy form fields shows: the state of each check box or drop-down field that
    /// starts in it, formatted like the run, and the content before, between and after the fields. The depth is the number of open
    /// fields, counted from the form field that shows its state.
    /// </summary>
    private static void AddNativeLegacyFormFieldRuns(List<WordParagraph> runs, WordParagraph paragraph, OfficeXmlNode run, OfficeXmlNode hyperlink,
        WordComplexFieldRunVisibility fieldVisibility, ref int depth, Dictionary<OfficeXmlNode, OfficeXmlNode>? markupRunSources) {
        static List<OfficeXmlNode> ReadContent(OfficeXmlNode source) => source.SelectedChildren().Where(child => !child.IsW("rPr")).ToList();
        OfficeXmlNode paragraphNode = paragraph.Node();
        OfficeXmlNode markup = default;
        List<OfficeXmlNode> content = ReadContent(run), drawn = content, shown = new();
        for (int index = 0; index < content.Count; index++) {
            OfficeXmlNode child = content[index];
            if (!child.IsW("fldChar")) {
                if (depth > 0 || !fieldVisibility.IsVisible || child.IsW("instrText") || child.IsW("delInstrText")) continue;
                if (markup.IsNone) {
                    // The markup of a tracked change keeps the children of the run in their order.
                    markup = ApplyNativeTrackedChangeMarkup(run);
                    if (markup != run && ReadContent(markup) is { } marked && marked.Count == content.Count) {
                        drawn = marked;
                        if (markupRunSources != null) markupRunSources[markup] = run;
                    } else markup = run;
                }
                shown.Add(drawn[index]);
                continue;
            }
            string? state = depth == 0 && fieldVisibility.IsVisible ? GetNativeLegacyFormFieldText(child) : null;
            fieldVisibility.Observe(child);
            if (depth > 0) {
                string? type = child.WAttr("fldCharType");
                if (type == "begin") depth++;
                else if (type == "end") depth--;
            }
            if (state == null) continue;
            AddShown();
            depth = 1;
            OfficeXmlNode resolvedRun = paragraphNode.CreateElement(WordXml.W, "r");
            OfficeXmlNode properties = run.WChild("rPr");
            if (properties.Exists) resolvedRun.Append(properties.Clone());
            resolvedRun.Append(CreateNativeTextElement(resolvedRun, state));
            runs.Add(paragraph._document.RunView(paragraphNode, run, hyperlink, resolvedRun));
        }
        AddShown();

        void AddShown() {
            if (shown.Count == 0) return;
            AppendNativeVisibleRunContent(runs, CreateNativeRunContentView(paragraph._document.RunView(paragraphNode, markup, hyperlink), shown.ToArray()));
            shown.Clear();
        }
    }

    /// <summary>
    /// Word draws a legacy check box that sizes itself as a square as tall and as wide as a line of its run's font, with the frame a
    /// little inside it.
    /// </summary>
    private static PdfCore.PdfTextRun? CreateNativeLegacyCheckBoxRun(string text, WordParagraph run, NativeTableStyleDefaults tableStyleDefaults,
        NativeDocumentDefaults nativeDefaults, NativeFontMap? fontMap, NativeResolvedTextStyle style) {
        // A drawing carries no link target, so a linked check box stays text.
        if (text is not (NativeCheckedBoxGlyph or NativeUncheckedBoxGlyph) || run.IsHyperlink && run.Hyperlink != null ||
            !run.RunNode().WElements("fldChar").Any(field => field.WChild("ffData").WChild("checkBox") is { Exists: true } box && box.WChild("size").IsNone)) return null;
        PdfCore.PdfTextRun metricStyle = CreateNativeCellTextRun(" ", run, tableStyleDefaults, nativeDefaults, fontMap, style);
        if (fontMap?.MeasureTextBox(metricStyle) is not { } font) return null;
        const double Inset = .78D, FrameWidth = .72D, CrossWidth = .48D;
        double line = style.EffectiveFontSize * ResolveNativeRunSingleLineHeight(run, nativeDefaults, GetNativeParagraphStyleDefaults(run),
            tableStyleDefaults.RunStyle, fontMap);
        double frame = line - 2D * Inset, side = frame - FrameWidth;
        if (!(side > FrameWidth)) return null;
        OfficeColor color = metricStyle.Color ?? OfficeColor.Black;
        var drawing = new OfficeDrawing(line, frame);
        void Add(OfficeShape shape, double width) {
            shape.StrokeColor = color;
            shape.StrokeWidth = width;
            drawing.AddShape(shape, Inset + FrameWidth / 2D, FrameWidth / 2D);
        }
        Add(OfficeShape.Rectangle(side, side), FrameWidth);
        if (text == NativeCheckedBoxGlyph) {
            Add(OfficeShape.Line(0D, 0D, side, side), CrossWidth);
            Add(OfficeShape.Line(side, 0D, 0D, side), CrossWidth);
        }
        return PdfCore.PdfTextRun.Inline(new PdfCore.PdfInlineImage(drawing, OfficeLength.Points(line), OfficeLength.Points(frame),
            text, OfficeLength.Points(Inset - font.Descent)) { SearchableText = text }, metricStyle);
    }

    private static OfficeXmlNode CreateNativeTextElement(OfficeXmlNode context, string text) {
        OfficeXmlNode element = context.CreateElement(WordXml.W, "t");
        element.SetInnerText(text);
        element.SetAttribute(WordXml.Xml, "space", "preserve");
        return element;
    }

    // Marks the text written for a w:sym, which is Unicode whatever the run's font. The code and font draw it when that font is available.
    private const string NativeProjectedSymbolAttribute = "projectedSymbol", NativeProjectedSymbolFontAttribute = "projectedSymbolFont";

    /// <summary>
    /// Replaces each <c>w:sym</c> of the run with the Unicode character it stands for. A symbol
    /// without a known character is left out here and reported by the content diagnostics. Mapped
    /// symbols get a run of their own, because text typed beside them can be codes of the run's font.
    /// </summary>
    private static IReadOnlyList<WordParagraph> ProjectNativeSymbolRun(WordParagraph source) {
        if (!source.RunNode().HasDescendant(WordXml.W, "sym")) return new[] { source };
        List<OfficeXmlNode> content = source.EffectiveRunContentNodes().Where(child => !child.IsW("rPr")).ToList();
        if (!content.Any(child => child.IsW("sym"))) return new[] { source };
        var runs = new List<WordParagraph>();
        var pending = new List<OfficeXmlNode>(content.Count);
        // Null for other text, and otherwise the font of the symbols.
        string? pendingFont = null;
        void Add(OfficeXmlNode element, string? font) {
            if (font != pendingFont) Flush();
            pendingFont = font;
            pending.Add(element);
        }
        void Flush() {
            if (pending.Count > 0) runs.Add(CreateNativeRunContentView(source, pending.ToArray()));
            pending.Clear();
        }
        foreach (OfficeXmlNode child in content) {
            if (!child.IsW("sym")) {
                Add(child, null);
            } else if (TryMapNativeSymbol(child, out string text)) {
                OfficeXmlNode element = CreateNativeTextElement(source.Node(), text);
                element.SetAttribute(OfficeXmlNamespaces.None, NativeProjectedSymbolAttribute, child.WAttr("char") ?? string.Empty);
                string font = (child.WAttr("font") ?? string.Empty).Trim();
                element.SetAttribute(OfficeXmlNamespaces.None, NativeProjectedSymbolFontAttribute, font);
                Add(element, font);
            }
        }
        Flush();
        // A run whose symbols are all left out stays, without content, as its paragraph's formatting.
        return runs.Count > 0 ? runs : new[] { CreateNativeRunContentView(source, pending) };
    }

    /// <summary>The character a run child without text of its own draws in the line: a symbol or a special hyphen.</summary>
    private static string? GetNativeInlineGlyphText(OfficeXmlNode child) =>
        child.IsW("sym") ? TryMapNativeSymbol(child, out string symbol) ? symbol : null :
        child.IsW("noBreakHyphen") || child.IsW("softHyphen") ? WordOwnedText.ReadVisibleRunControl(child) : null;

    /// <summary>
    /// Maps a <c>w:sym</c> to Unicode: Symbol, Wingdings and Webdings codes through the font's
    /// encoding, and plain Unicode characters of other text fonts as written. Private-use codes and
    /// other symbol fonts, such as Wingdings 2, have no standard character.
    /// </summary>
    private static bool TryMapNativeSymbol(OfficeXmlNode symbol, out string text) {
        text = string.Empty;
        if (!int.TryParse(symbol.WAttr("char"), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out int code)) return false;
        string font = (symbol.WAttr("font") ?? string.Empty).Trim();
        if (OfficeIMO.Pdf.PdfSymbolicFontEncoding.ForFamily(font) is string encoding) {
            int value = code >= 0xF000 && code <= 0xF0FF ? code - 0xF000 : code;
            if (value < 0x20 || value > 0xFF) return false;
            text = OfficeIMO.Pdf.PdfSymbolicFontEncoding.GetCharacter(encoding, value);
            return text.Length > 0;
        }
        if (IsNativeSymbolEncodedFont(font) || code < 0x20 || code > 0xFFFF ||
            code >= 0xD800 && code <= 0xDFFF || code >= 0xE000 && code <= 0xF8FF) return false;
        text = ((char)code).ToString();
        return true;
    }

    /// <summary>
    /// Maps text typed in a symbol font, which Word stores as private-use codes U+F020 to U+F0FF,
    /// to the Unicode characters those glyphs stand for. Text without such codes is left as it is.
    /// </summary>
    private static bool TryMapNativeSymbolFontText(string text, string? fontFamily, out string mapped) {
        mapped = text;
        int first = -1;
        for (int index = 0; index < text.Length; index++) {
            if (text[index] >= '\uF020' && text[index] <= '\uF0FF') { first = index; break; }
        }
        if (first < 0) return false;
        string font = NormalizeNativeFontName(fontFamily);
        if (!IsNativeSymbolFont(font)) font = string.Empty;
        string? encoding = OfficeIMO.Pdf.PdfSymbolicFontEncoding.ForFamily(font);
        var builder = new StringBuilder(text.Length);
        builder.Append(text, 0, first);
        for (int index = first; index < text.Length; index++) {
            char character = text[index];
            if (character < '\uF020' || character > '\uF0FF') {
                builder.Append(character);
                continue;
            }
            if (encoding != null) {
                // The font keeps each character code at the private-use character 0xF000 above it.
                string decoded = OfficeIMO.Pdf.PdfSymbolicFontEncoding.GetCharacter(encoding, character - 0xF000);
                builder.Append(decoded.Length > 0 ? decoded : character.ToString());
                continue;
            }
            // Outside a known symbol font a private-use code may belong to the run's own font and stays as written,
            // except U+F0B7, which is the Symbol bullet wherever it appears.
            (string marker, _) = OfficeTextListMarkerNormalizer.Normalize(character.ToString(), font.Length == 0 ? null : font);
            builder.Append(marker.Length > 0 ? marker : character.ToString());
        }
        mapped = builder.ToString();
        // Text left as written keeps its own font, which may be the one that draws those private-use glyphs.
        return !string.Equals(mapped, text, StringComparison.Ordinal);
    }

    /// <summary>
    /// Maps symbol-font text of <paramref name="run"/> to Unicode and lets the mapped text use the
    /// text font. The run's own font slots count too: Word keeps a symbol typed into a text run as
    /// its private-use code and records the symbol font in one of the run's font slots.
    /// </summary>
    private static void MapNativeSymbolFontText(ref string text, ref NativeResolvedTextStyle style, WordParagraph? run, NativeFontMap? fontMap = null) {
        if (run != null && fontMap != null && TryUseNativeSymbolFont(run, fontMap, ref text, ref style)) return;
        string? font = style.FontFamily;
        bool projected = run != null && run.EffectiveRunContentNodes().Any(element => element.Attribute(OfficeXmlNamespaces.None, NativeProjectedSymbolAttribute) != null);
        // The PDF text draws the codes of these fonts itself, with the font or as the characters they stand for.
        if (!projected && PdfCore.PdfSymbolicFontEncoding.ForFamily(NormalizeNativeFontName(font)) != null) return;
        // A font that isn't available is no longer in the style, so it is named again when it is the font of all the run's letters.
        if (!projected && run != null && !IsNativeSymbolFont(NormalizeNativeFontName(font)) &&
            GetNativeSymbolLetterFont(style.SymbolFonts) is string letters) {
            style = style with { FontFamily = letters };
            return;
        }
        if (!IsNativeSymbolFont(NormalizeNativeFontName(font)) && run != null && (GetNativeRunSymbolFont(run) ?? style.SymbolFonts.HighAnsi) is string slot) font = slot;
        if (!TryMapNativeSymbolFontText(text, font, out string mapped) &&
            !(projected && IsNativeSymbolFont(NormalizeNativeFontName(font)))) return;
        text = mapped;
        // The mapped characters are no codes, so the run's symbol font must not draw its non-ASCII ones either.
        NativeScriptFonts? scripts = style.ScriptFonts;
        if (IsNativeSymbolFont(NormalizeNativeFontName(scripts?.HighAnsi))) scripts = scripts! with { HighAnsi = null };
        style = style with { FontFamily = null, ScriptFonts = scripts };
    }

    /// <summary>Writes the symbols of a run as the codes of their own font, when that font is available.</summary>
    private static bool TryUseNativeSymbolFont(WordParagraph run, NativeFontMap fontMap, ref string text, ref NativeResolvedTextStyle style) {
        var symbols = run.EffectiveRunContentNodes().Where(element => element.Attribute(OfficeXmlNamespaces.None, NativeProjectedSymbolAttribute) != null).ToList();
        if (symbols.Count == 0 || string.Concat(symbols.Select(symbol => symbol.InnerText)) != text) return false;
        string? font = symbols[0].Attribute(OfficeXmlNamespaces.None, NativeProjectedSymbolFontAttribute);
        // Another font that stands in for the symbol font has its characters, not its codes.
        if (PdfCore.PdfSymbolicFontEncoding.ForFamily(font ?? string.Empty) is not { } encoding || !fontMap.TryGetNamedFontFamily(font, out string? registered) ||
            PdfCore.PdfSymbolicFontEncoding.ForFamily(registered!) != encoding) return false;
        text = string.Concat(symbols.Select(symbol => (char)(0xF000 | int.Parse(symbol.Attribute(OfficeXmlNamespaces.None, NativeProjectedSymbolAttribute)!,
            NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture))));
        style = style with { FontFamily = registered, ScriptFonts = null };
        return true;
    }

    /// <summary>
    /// The run's effective Latin fonts, from its own formatting or its styles, when non-ASCII characters take a symbol
    /// font. A run drawn with its complex-script or East Asian font has none.
    /// </summary>
    private static NativeRunFontFamilies GetNativeSymbolFontFamilies(WordParagraph run, NativeRunFontFamilies families) {
        if (!IsNativeSymbolFont(NormalizeNativeFontName(families.HighAnsi))) return default;
        string? own = EnumerateNativeParagraphOwnFontFamilies(run).FirstOrDefault();
        return own == null || own == families.Ascii || own == families.HighAnsi ? new(families.Ascii, families.HighAnsi) : default;
    }

    /// <summary>The font whose codes all the letters are, or null when only some of them, or none, are codes.</summary>
    private static string? GetNativeSymbolLetterFont(NativeRunFontFamilies fonts) =>
        string.Equals(fonts.Ascii, fonts.HighAnsi, StringComparison.OrdinalIgnoreCase) &&
        PdfCore.PdfSymbolicFontEncoding.ForFamily(NormalizeNativeFontName(fonts.HighAnsi)) != null ? fonts.HighAnsi : null;

    private static string? GetNativeRunSymbolFont(WordParagraph run) =>
        GetNativeSymbolFont(run.RunNode().WChild("rPr").WChild("rFonts"));

    private static string? GetNativeSymbolFont(OfficeXmlNode fonts) {
        if (fonts.IsNone) return null;
        foreach (string slot in new[] { "ascii", "hAnsi", "cs", "eastAsia" }) {
            string? name = fonts.WAttr(slot);
            if (IsNativeSymbolFont(NormalizeNativeFontName(name))) return name;
        }
        return null;
    }

    // Resolved styles may carry a quoted family list; the first family decides the encoding.
    private static string NormalizeNativeFontName(string? fontFamily) =>
        (fontFamily ?? string.Empty).Split(',')[0].Trim().Trim('"', '\'').Trim();

    private static bool IsNativeSymbolFont(string font) =>
        string.Equals(font, "Symbol", StringComparison.OrdinalIgnoreCase) || IsNativeSymbolEncodedFont(font);

    private static bool IsNativeSymbolEncodedFont(string font) =>
        font.StartsWith("Wingdings", StringComparison.OrdinalIgnoreCase) ||
        font.StartsWith("Webdings", StringComparison.OrdinalIgnoreCase) ||
        font.StartsWith("Zapf", StringComparison.OrdinalIgnoreCase) ||
        font.StartsWith("Marlett", StringComparison.OrdinalIgnoreCase) ||
        font.StartsWith("MT Extra", StringComparison.OrdinalIgnoreCase) ||
        font.StartsWith("Monotype Sorts", StringComparison.OrdinalIgnoreCase) ||
        font.StartsWith("Bookshelf Symbol", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Adds the base text of the ruby in <paramref name="run"/>. The ruby annotation above it is not
    /// drawn; the content diagnostics report it.
    /// </summary>
    private static void AddNativeRubyBaseRuns(List<WordParagraph> runs, WordParagraph paragraph,
        OfficeXmlNode run, OfficeXmlNode hyperlink, Dictionary<OfficeXmlNode, OfficeXmlNode>? markupRunSources) {
        OfficeXmlNode paragraphNode = paragraph.Node();
        OfficeXmlNode markupRun = ApplyMarkup(run);
        WordParagraph view = paragraph._document.RunView(paragraphNode, markupRun, hyperlink);
        // A hidden run hides its ruby too; its base runs are not projected as visible text.
        if (IsNativeHiddenTextRun(view, paragraph)) {
            runs.Add(view);
            return;
        }
        var pending = new List<OfficeXmlNode>();
        // The markup run is a copy outside the tracked change, so its base runs are read from the run itself.
        var rubies = new Queue<OfficeXmlNode>(run.WElements("ruby"));
        foreach (OfficeXmlNode child in markupRun.Elements()) {
            if (child.IsW("rPr")) continue;
            if (!child.IsW("ruby")) {
                pending.Add(child);
                continue;
            }
            if (pending.Count > 0) {
                AppendNativeVisibleRunContent(runs, CreateNativeRunContentView(view, pending.ToArray()));
                pending.Clear();
            }
            foreach ((OfficeXmlNode baseRun, OfficeXmlNode baseHyperlink) in EnumerateNativeRubyBaseRuns(rubies.Dequeue().WChild("rubyBase"), hyperlink))
                AppendNativeVisibleRunContent(runs, paragraph._document.RunView(paragraphNode, ApplyMarkup(baseRun), baseHyperlink));
        }
        if (pending.Count > 0) AppendNativeVisibleRunContent(runs, CreateNativeRunContentView(view, pending));

        OfficeXmlNode ApplyMarkup(OfficeXmlNode source) {
            OfficeXmlNode markup = ApplyNativeTrackedChangeMarkup(source);
            if (markup != source && markupRunSources != null) markupRunSources[markup] = source;
            return markup;
        }
    }

    // The runs of a ruby's base text, also inside its fields, links, direction marks and visible tracked changes, each with
    // the link it is in: one of the base text's own, or the one around the ruby.
    private static IEnumerable<(OfficeXmlNode Run, OfficeXmlNode Hyperlink)> EnumerateNativeRubyBaseRuns(OfficeXmlNode rubyBase, OfficeXmlNode hyperlink) {
        var pending = new Stack<(OfficeXmlNode Next, OfficeXmlNode Hyperlink)>();
        pending.Push((rubyBase.FirstChild, hyperlink));
        while (pending.Count > 0) {
            (OfficeXmlNode element, OfficeXmlNode link) = pending.Pop();
            if (element.IsNone) continue;
            pending.Push((element.NextSibling, link));
            if (element.IsW("r")) yield return (element, link);
            else if (element.IsW("hyperlink")) pending.Push((element.FirstChild, element));
            else if (element.IsW("fldSimple") || IsNativeInlineWrapper(element)) pending.Push((element.FirstChild, link));
            else if (GetNativeVisibleRevisionContainer(element) is { Exists: true } revision) pending.Push((revision.FirstChild, link));
        }
    }
}
