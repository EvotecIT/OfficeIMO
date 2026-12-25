using System.Globalization;
using System.Text;
using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>How a paragraph's text looks through its styles, before any formatting of its own runs.</summary>
        private readonly record struct TextLook(string? Color, int HalfPoints, bool Bold, bool Italic, bool Caps, bool SmallCaps, int SpacingTwips);

        /// <summary>The indents a paragraph shows, in twips. A hanging first line is negative.</summary>
        private readonly record struct ShownIndent(int Start, int End, int FirstLine);

        private static TextLook ReadTextLook(IEnumerable<OfficeXmlNode> sources, WordDocument document) {
            string? color = null;
            int? size = null, spacing = null;
            bool? bold = null, italic = null, caps = null, smallCaps = null;
            foreach (OfficeXmlNode properties in sources) {
                if (properties.IsNone) continue;
                if (color == null && properties.WChild("color") is { Exists: true } colorNode)
                    color = NormalizeSixDigitHexColor(WordConverterNodes.ResolveColorHex(colorNode, document)) ?? "auto";
                size ??= properties.WChild("sz").WInt32("val");
                spacing ??= properties.WChild("spacing").WInt32("val");
                bold ??= Toggle(properties, "b");
                italic ??= Toggle(properties, "i");
                caps ??= Toggle(properties, "caps");
                smallCaps ??= Toggle(properties, "smallCaps");
            }
            return new TextLook(color == "auto" ? null : color, size ?? DefaultRunHalfPoints, bold == true, italic == true, caps == true, smallCaps == true, spacing ?? 0);
        }

        private static bool? Toggle(OfficeXmlNode properties, string name) =>
            properties.WChild(name) is { Exists: true } toggle ? toggle.IsOn() : null;

        private static IEnumerable<OfficeXmlNode> StyleTextSources(WordDocument document, string? styleId, string type = "paragraph") =>
            WordRunFormatting.GetStyleChain(WordRunFormatting.GetStylesRoot(document), styleId, type).Select(style => style.WChild("rPr"));

        private static OfficeXmlNode DefaultTextSource(WordDocument document) =>
            WordRunFormatting.GetStylesRoot(document).WChild("docDefaults").WChild("rPrDefault").WChild("rPr");

        /// <summary>The look of a paragraph style outside a table; the default paragraph style's without an identifier.</summary>
        private static TextLook StyleTextLook(WordDocument document, string? styleId) =>
            ReadTextLook(StyleTextSources(document, styleId).Append(DefaultTextSource(document)), document);

        private static TextLook DefaultTextLook(WordDocument document) => ReadTextLook(new[] { DefaultTextSource(document) }, document);

        /// <summary>
        /// The look of a paragraph's text through its own and its table's style. Bold, italic and capitals set by both
        /// cancel each other out; a style and the styles it is based on count once. A level that sets none takes the document
        /// default, so the default has to be taken back out once.
        /// </summary>
        private static TextLook ParagraphTextLook(WordParagraph paragraph) {
            OfficeXmlNode[] table = WordRunFormatting.EnumerateTableRunPropertySources(paragraph.ParagraphNode,
                WordRunFormatting.GetStylesRoot(paragraph._document)).Append(DefaultTextSource(paragraph._document)).ToArray();
            TextLook own = StyleTextLook(paragraph._document, paragraph.StyleId), ofTable = ReadTextLook(table, paragraph._document),
                defaults = DefaultTextLook(paragraph._document);
            return ReadTextLook(StyleTextSources(paragraph._document, paragraph.StyleId).Concat(table), paragraph._document) with {
                Bold = own.Bold ^ ofTable.Bold ^ defaults.Bold, Italic = own.Italic ^ ofTable.Italic ^ defaults.Italic,
                Caps = own.Caps ^ ofTable.Caps ^ defaults.Caps, SmallCaps = own.SmallCaps ^ ofTable.SmallCaps ^ defaults.SmallCaps
            };
        }

        /// <summary>
        /// The look of a run through its character style over its paragraph's. As in Word, bold, italic and capitals set
        /// by both styles cancel each other out. What the run sets itself is left as the paragraph has it.
        /// </summary>
        private static TextLook CharacterTextLook(WordParagraph run, TextLook paragraph, bool includeStyle) {
            OfficeXmlNode direct = run.RunPropertiesNode();
            TextLook look = paragraph;
            if (!includeStyle || string.IsNullOrEmpty(run.CharacterStyleId)) return WithDirectOffSwitches(look);
            TextLook defaults = DefaultTextLook(run._document);
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode properties in StyleTextSources(run._document, run.CharacterStyleId, "character")) {
                bool Sets(string name) => properties.WChild(name).Exists && seen.Add(name) && direct.WChild(name).IsNone;
                if (Sets("color")) look = look with { Color = NormalizeSixDigitHexColor(WordConverterNodes.ResolveColorHex(properties.WChild("color"), run._document)) };
                if (Sets("sz") && properties.WChild("sz").WInt32("val") is int size) look = look with { HalfPoints = size };
                if (Sets("spacing") && properties.WChild("spacing").WInt32("val") is int spacing) look = look with { SpacingTwips = spacing };
                if (Sets("b")) look = look with { Bold = Toggle(properties, "b") == true ^ paragraph.Bold ^ defaults.Bold };
                if (Sets("i")) look = look with { Italic = Toggle(properties, "i") == true ^ paragraph.Italic ^ defaults.Italic };
                if (Sets("caps")) look = look with { Caps = Toggle(properties, "caps") == true ^ paragraph.Caps ^ defaults.Caps };
                if (Sets("smallCaps")) look = look with { SmallCaps = Toggle(properties, "smallCaps") == true ^ paragraph.SmallCaps ^ defaults.SmallCaps };
            }
            return WithDirectOffSwitches(look);

            // Direct capitals and off switches are written with the run's own formatting; bold and italic only when on.
            TextLook WithDirectOffSwitches(TextLook shown) {
                if (IsExplicitlyDisabled(direct.WChild("b"))) shown = shown with { Bold = false };
                if (IsExplicitlyDisabled(direct.WChild("i"))) shown = shown with { Italic = false };
                return shown;
            }
        }

        /// <summary>The CSS that turns text looking like <paramref name="inherited"/> into <paramref name="look"/>.</summary>
        private static List<string> TextLookCss(TextLook look, TextLook inherited, WordHtmlExportOptions options) {
            var css = new List<string>();
            if (look.HalfPoints != inherited.HalfPoints)
                css.Add("font-size:" + (look.HalfPoints / 2D).ToString("0.##", CultureInfo.InvariantCulture) + "pt");
            if (look.Bold != inherited.Bold) css.Add(look.Bold ? "font-weight:bold" : "font-weight:normal");
            if (look.Italic != inherited.Italic) css.Add(look.Italic ? "font-style:italic" : "font-style:normal");
            if (look.Caps != inherited.Caps) css.Add(look.Caps ? "text-transform:uppercase" : "text-transform:none");
            if (look.SmallCaps != inherited.SmallCaps) css.Add(look.SmallCaps ? "font-variant:small-caps" : "font-variant:normal");
            if (look.SpacingTwips != inherited.SpacingTwips)
                css.Add("letter-spacing:" + (look.SpacingTwips == 0 ? "normal" : SpacingCss(look.SpacingTwips)));
            if (options.IncludeRunColorStyles && look.Color != inherited.Color) css.Add("color:#" + (look.Color ?? "000000"));
            return css;
        }

        /// <summary>Whether the page has the WordLike rules, whose body and heading text then takes the document's styles.</summary>
        private static bool WritesPageTextRules(WordHtmlExportOptions options) =>
            options.DocumentOutput.Shell == OfficeHtmlShell.Document && options.DocumentOutput.DefaultStyles == OfficeHtmlStyleDelivery.Inline &&
            options.Theme == null && options.Style == OfficeHtmlStyle.WordLike && options.ExportProfile == WordHtmlExportProfile.SemanticDocument;

        /// <summary>
        /// Whether text starts from the WordLike stylesheet alone, as in a fragment or with an external stylesheet, so its
        /// elements write what the document's styles change. A theme, another style or the caller's own CSS keeps its design.
        /// </summary>
        private static bool WritesTextOverStylesheet(WordHtmlExportOptions options) =>
            !WritesPageTextRules(options) && options.DocumentOutput.DefaultStyles != OfficeHtmlStyleDelivery.None &&
            options.Theme == null && options.Style == OfficeHtmlStyle.WordLike && options.ExportProfile == WordHtmlExportProfile.SemanticDocument;

        /// <summary>The look the WordLike stylesheet gives body text; a heading's own size and weight always differ from it.</summary>
        private static TextLook StylesheetLook => new(null, 22, false, false, false, false, 0);

        /// <summary>
        /// The page's rules for body text and headings, from the default paragraph style and the heading styles, so a
        /// paragraph writes only what its own style changes.
        /// </summary>
        private static string GetDocumentTextCss(WordDocument document, WordHtmlExportOptions options) {
            if (!WritesPageTextRules(options)) return string.Empty;

            TextLook body = StyleTextLook(document, null);
            string? bodyAlignment = AlignmentCss(DefaultParagraphSources(document));
            var css = new StringBuilder();
            AppendRule("body", TextLookCss(body, StylesheetLook, options), bodyAlignment);

            WordStyleCatalog styles = WordStyleCatalog.For(document);
            for (int level = 1; level <= 6; level++) {
                string styleId = document.ResolveBuiltInStyleId("Heading" + level.ToString(CultureInfo.InvariantCulture));
                if (styles.FindStyleNodeById(styleId).IsNone) continue;

                TextLook look = StyleTextLook(document, styleId);
                // The stylesheet gives headings their own size, weight and colour, so all three are written.
                List<string> declarations = TextLookCss(look, body with { HalfPoints = -1, Bold = !look.Bold }, options);
                if (options.IncludeRunColorStyles && look.Color == body.Color) declarations.Add("color:inherit");
                OfficeXmlNode[] sources = WordRunFormatting.GetStyleChain(WordRunFormatting.GetStylesRoot(document), styleId, "paragraph")
                    .Select(style => style.WChild("pPr"))
                    .Append(WordRunFormatting.GetStylesRoot(document).WChild("docDefaults").WChild("pPrDefault").WChild("pPr")).ToArray();
                if (options.IncludeParagraphSpacingStyles) {
                    (int before, int after) = ResolveSpacing(sources);
                    declarations.Add("margin-top:" + SpacingCss(before));
                    declarations.Add("margin-bottom:" + SpacingCss(after));
                }
                string? alignment = AlignmentCss(sources);
                AppendRule("h" + level.ToString(CultureInfo.InvariantCulture), declarations, alignment == bodyAlignment ? null : alignment ?? "left");
            }
            return css.ToString();

            void AppendRule(string selector, List<string> declarations, string? alignment) {
                if (alignment != null) declarations.Add("text-align:" + alignment);
                if (declarations.Count > 0) css.Append(selector).Append('{').Append(string.Join(";", declarations)).Append('}');
            }
        }

        private static string? AlignmentCss(IEnumerable<OfficeXmlNode> sources) {
            foreach (OfficeXmlNode properties in sources) {
                if (properties.WChild("jc").WVal() is not { } token) continue;
                return token switch {
                    "center" => "center",
                    "right" or "end" => "right",
                    "both" or "distribute" => "justify",
                    _ => null
                };
            }
            return null;
        }

        private static OfficeXmlNode NearestProperty(WordParagraph paragraph, string name) {
            foreach (OfficeXmlNode properties in WordRunFormatting.EnumerateEffectiveParagraphPropertySources(paragraph)) {
                OfficeXmlNode property = properties.WChild(name);
                if (property.Exists) return property;
            }
            return OfficeXmlNode.None;
        }

        /// <summary>The indents of a paragraph through its own formatting and its styles.</summary>
        private static ShownIndent IndentOf(WordParagraph paragraph) {
            int? start = null, end = null, firstLine = null;
            foreach (OfficeXmlNode properties in WordRunFormatting.EnumerateEffectiveParagraphPropertySources(paragraph)) {
                OfficeXmlNode indent = properties.WChild("ind");
                if (indent.IsNone) continue;
                start ??= ParseTwips(indent.WAttr("left") ?? indent.WAttr("start"));
                end ??= ParseTwips(indent.WAttr("right") ?? indent.WAttr("end"));
                firstLine ??= ParseTwips(indent.WAttr("hanging")) is int hanging ? -hanging : ParseTwips(indent.WAttr("firstLine"));
            }
            return new ShownIndent(start ?? 0, end ?? 0, firstLine ?? 0);
        }

        /// <summary>The borders of a paragraph, each edge from its own formatting or else the nearest style that sets it.</summary>
        private static WordParagraphBorders BordersOf(WordParagraph paragraph) {
            if (NearestProperty(paragraph, "pBdr").IsNone) return paragraph.Borders;
            OfficeXmlNode[] sources = WordRunFormatting.EnumerateEffectiveParagraphPropertySources(paragraph)
                .Select(properties => properties.WChild("pBdr")).Where(borders => borders.Exists).ToArray();
            OfficeXmlNode shown = OfficeXmlNode.None.CreateElement(WordXml.W, "pPr");
            OfficeXmlNode shownBorders = shown.CreateElement(WordXml.W, "pBdr");
            foreach (string side in BorderGroupEdges) {
                OfficeXmlNode edge = sources.Select(borders => borders.WChild(side)).FirstOrDefault(value => value.Exists);
                if (edge.IsNone) continue;
                OfficeXmlNode copy = edge.Clone();
                if (WordConverterNodes.ResolveBorderColorHex(edge, paragraph._document) is { } color)
                    copy.SetAttribute(WordXml.W, "color", color);
                shownBorders.Append(copy);
            }
            shown.Append(shownBorders);
            return new WordParagraphBorders(paragraph._document, () => shown, _ => shown);
        }

        /// <summary>The background of a paragraph from its own formatting or the nearest style that sets one.</summary>
        private static string? ShadingOf(WordParagraph paragraph) =>
            NormalizeSixDigitHexColor(paragraph.ShadingFillValue) ??
            NormalizeSixDigitHexColor(WordConverterNodes.ResolveShadingFillColorHex(NearestProperty(paragraph, "shd"), paragraph._document));

        /// <summary>Whether a paragraph starts a page. Word ignores the setting inside a table.</summary>
        private static bool StartsPage(WordParagraph paragraph) =>
            NearestProperty(paragraph, "pageBreakBefore").IsOn() && paragraph.ParagraphNode.Ancestor(WordXml.W, "tc").IsNone;

        /// <summary>A page break inside a paragraph: an empty block, since a break applies to blocks and not to a line break.</summary>
        private static IElement CreatePageBreakElement(IDocument htmlDoc) {
            var element = CreateOutputElement(htmlDoc, "span");
            SetOutputAttribute(htmlDoc, element, "class", HtmlWordRoundTripMarkers.PageBreakClass, "RunBreak:page");
            SetOutputAttribute(htmlDoc, element, "style", "display:block;break-after:page", "RunBreak:page");
            return element;
        }
    }
}
