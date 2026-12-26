using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// The formatting a paragraph and its run actually get, resolved through direct formatting, the character and
    /// paragraph styles and what they are based on, the table style, the document defaults and the theme. It is a
    /// snapshot: read <see cref="WordParagraph.EffectiveFormatting"/> again after changing the document. A value is
    /// null where nothing in that chain sets it, so the application's own default applies.
    /// </summary>
    public sealed class WordEffectiveFormatting {
        internal WordEffectiveFormatting(WordParagraph paragraph) {
            List<OfficeXmlNode> run = WordRunFormatting.EnumerateEffectiveRunPropertySources(paragraph).ToList();
            List<OfficeXmlNode> block = WordRunFormatting.EnumerateEffectiveParagraphPropertySources(paragraph).ToList();
            WordDocument document = paragraph._document;

            FontFamily = ResolveFontFamily(run, document);
            if (Number(First(run, "sz").WVal()) is int halfPoints) FontSize = OfficeLength.Points(halfPoints / 2D);
            List<List<OfficeXmlNode>> toggleSources = ToggleSources(paragraph);
            Bold = StyleToggle(toggleSources, "b");
            Italic = StyleToggle(toggleSources, "i");
            StrikethroughStyle = Toggle(run, "dstrike") ? OfficeTextDecorationStyle.Double
                : StyleToggle(toggleSources, "strike") ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
            Hidden = StyleToggle(toggleSources, "vanish");
            bool caps = StyleToggle(toggleSources, "caps");
            bool smallCaps = StyleToggle(toggleSources, "smallCaps");
            Capitalization = caps ? OfficeCapitalization.AllCaps : smallCaps ? OfficeCapitalization.SmallCaps : OfficeCapitalization.None;
            if (First(run, "u").WVal() is { } underline && WordUnderlineStyleTokens.TryParse(underline, out WordUnderlineStyle underlineStyle)) {
                UnderlineStyle = underlineStyle == WordUnderlineStyle.None ? null : WordTextFormattingMaps.ToOffice(underlineStyle);
            }
            OfficeXmlNode color = First(run, "color");
            if (color.Exists && (color.WVal() != "auto" || color.WAttr("themeColor") != null)) {
                Color = Helpers.ParseNativeColor(WordRunFormatting.ResolveColorHex(color, document));
            }
            if (First(run, "highlight").WVal() is { } highlight && highlight != "none" &&
                WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(highlight, out WordHighlightColor highlightColor)) Highlight = highlightColor;
            if (First(run, "vertAlign").WVal() is { } position &&
                WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(position, out WordVerticalTextPosition textPosition)) Baseline = WordTextFormattingMaps.ToOffice(textPosition);
            if (Number(First(run, "spacing").WVal()) is int spacing) CharacterSpacing = Twips(spacing);

            if (First(block, "jc").WVal() is { } alignment && WordParagraphAlignmentTokens.TryParse(alignment, out WordParagraphAlignment paragraphAlignment)) {
                Alignment = WordTextFormattingMaps.ToOffice(paragraphAlignment);
                JustificationVariant = WordTextFormattingMaps.Variant(paragraphAlignment);
            }
            SpacingBefore = TwipsAttribute(block, "spacing", "before");
            SpacingAfter = TwipsAttribute(block, "spacing", "after");
            OfficeXmlNode line = First(block, "spacing", node => node.WAttr("line") != null);
            if (line.Exists) LineSpacing = WordLineSpacing.Read(line.WAttr("line"), line.WAttr("lineRule"));
            IndentStart = TwipsAttribute(block, "ind", "left", "start");
            IndentEnd = TwipsAttribute(block, "ind", "right", "end");
            OfficeXmlNode firstLine = First(block, "ind", node => node.WAttr("firstLine") != null || node.WAttr("hanging") != null);
            if (Number(firstLine.WAttr("hanging")) is int hanging) HangingIndent = Twips(hanging);
            else if (Number(firstLine.WAttr("firstLine")) is int first) FirstLineIndent = Twips(first);
            KeepWithNext = Toggle(block, "keepNext");
            KeepLinesTogether = Toggle(block, "keepLines");
            PageBreakBefore = Toggle(block, "pageBreakBefore");
            if (Number(First(block, "outlineLvl").WVal()) is int level && level is >= 0 and <= 8) OutlineLevel = level;
        }

        /// <summary>The font family of Latin text.</summary>
        public string? FontFamily { get; }

        /// <summary>The font size.</summary>
        public OfficeLength? FontSize { get; }

        /// <summary>Whether the text is bold.</summary>
        public bool Bold { get; }

        /// <summary>Whether the text is italic.</summary>
        public bool Italic { get; }

        /// <summary>Whether the text is underlined.</summary>
        public bool Underline => UnderlineStyle != null;

        /// <summary>The underline style, or null for none.</summary>
        public OfficeTextDecorationStyle? UnderlineStyle { get; }

        /// <summary>Whether the text is struck through.</summary>
        public bool Strikethrough => StrikethroughStyle != OfficeTextDecorationStyle.None;
        /// <summary>Resolved strike-through pattern.</summary>
        public OfficeTextDecorationStyle StrikethroughStyle { get; }

        /// <summary>Whether the text is hidden.</summary>
        public bool Hidden { get; }

        /// <summary>Whether the text shows in capitals or small capitals.</summary>
        public OfficeCapitalization Capitalization { get; }

        /// <summary>The text colour with theme colours resolved, or null for automatic.</summary>
        public OfficeColor? Color { get; }

        /// <summary>The highlight, or null for none.</summary>
        public WordHighlightColor? Highlight { get; }

        /// <summary>Superscript or subscript, or null when not set.</summary>
        public OfficeTextBaseline? Baseline { get; }

        /// <summary>The extra space between characters, negative when condensed.</summary>
        public OfficeLength? CharacterSpacing { get; }

        /// <summary>The paragraph alignment.</summary>
        public OfficeAlignment? Alignment { get; }

        /// <summary>The Word-specific justification variant, such as kashida elongation, or null for none.</summary>
        public WordJustificationVariant? JustificationVariant { get; }

        /// <summary>The space before the paragraph.</summary>
        public OfficeLength? SpacingBefore { get; }

        /// <summary>The space after the paragraph.</summary>
        public OfficeLength? SpacingAfter { get; }

        /// <summary>The line spacing.</summary>
        public OfficeLineSpacing? LineSpacing { get; }

        /// <summary>The indentation before the paragraph (left, in left-to-right text).</summary>
        public OfficeLength? IndentStart { get; }

        /// <summary>The indentation after the paragraph (right, in left-to-right text).</summary>
        public OfficeLength? IndentEnd { get; }

        /// <summary>The extra indentation of the first line, or null when it has none or hangs.</summary>
        public OfficeLength? FirstLineIndent { get; }

        /// <summary>How far the lines after the first are indented past it, or null when the first line doesn't hang.</summary>
        public OfficeLength? HangingIndent { get; }

        /// <summary>Whether the paragraph stays on the same page as the next one.</summary>
        public bool KeepWithNext { get; }

        /// <summary>Whether the paragraph's lines stay on one page.</summary>
        public bool KeepLinesTogether { get; }

        /// <summary>Whether the paragraph starts a new page.</summary>
        public bool PageBreakBefore { get; }

        /// <summary>The outline level from 0 (level 1) to 8, or null for body text.</summary>
        public int? OutlineLevel { get; }

        /// <summary>
        /// The font family of the paragraph's Latin text alone, as <see cref="FontFamily"/> resolves it, for a caller
        /// that needs only the font of many runs.
        /// </summary>
        internal static string? ResolveFontFamily(WordParagraph paragraph) =>
            ResolveFontFamily(WordRunFormatting.EnumerateEffectiveRunPropertySources(paragraph), paragraph._document);

        internal static string? ResolveFontFamily(IEnumerable<OfficeXmlNode> sources, WordDocument document) {
            foreach (OfficeXmlNode properties in sources) {
                OfficeXmlNode fonts = properties.WChild("rFonts");
                if (!fonts.Exists) continue;
                string? ascii = fonts.WAttr("ascii");
                string? highAnsi = fonts.WAttr("hAnsi");
                string? theme = fonts.WAttr("asciiTheme") ?? fonts.WAttr("hAnsiTheme");
                if (theme == null && ascii == null && highAnsi == null) continue;
                if (theme == null) return ascii ?? highAnsi;
                WordThemeFont role = theme.StartsWith("major", StringComparison.Ordinal) ? WordThemeFont.Major : WordThemeFont.Minor;
                return document.Theme.GetFont(role) ?? ascii ?? highAnsi;
            }
            return null;
        }

        private static OfficeXmlNode First(List<OfficeXmlNode> sources, string name, Func<OfficeXmlNode, bool>? accept = null) {
            foreach (OfficeXmlNode properties in sources) {
                OfficeXmlNode child = properties.WChild(name);
                if (child.Exists && (accept == null || accept(child))) return child;
            }
            return default;
        }

        private static bool Toggle(List<OfficeXmlNode> sources, string name) => First(sources, name).OnOff() == true;

        // Toggle run properties (bold, italic, caps and the like) follow their own cascade: direct formatting is absolute,
        // and the character, paragraph and table style levels are combined as toggles (each style's own based-on chain
        // resolves to one value first), with a level that doesn't set the property taking the document default.
        private static List<List<OfficeXmlNode>> ToggleSources(WordParagraph paragraph) {
            OfficeXmlNode styles = WordRunFormatting.GetStylesRoot(paragraph._document);
            return ToggleSources(styles, WordRunFormatting.GetDirectRunProperties(paragraph), paragraph.CharacterStyleId, paragraph.StyleId, paragraph.ParagraphNode);
        }

        private static List<List<OfficeXmlNode>> ToggleSources(OfficeXmlNode styles, OfficeXmlNode direct, string? characterStyleId,
            string? paragraphStyleId, OfficeXmlNode paragraph) => new() {
                direct.IsNone ? new List<OfficeXmlNode>() : new List<OfficeXmlNode> { direct },
                StyleRunProperties(WordRunFormatting.GetStyleChain(styles, characterStyleId, "character")),
                StyleRunProperties(WordRunFormatting.GetStyleChain(styles, paragraphStyleId, "paragraph")),
                WordRunFormatting.EnumerateTableRunPropertySources(paragraph, styles).ToList(),
                new List<OfficeXmlNode> { styles.WChild("docDefaults").WChild("rPrDefault").WChild("rPr") }
            };

        /// <summary>Whether a run or paragraph mark with these direct properties is hidden, as <see cref="Hidden"/> resolves it.</summary>
        internal static bool IsHidden(OfficeXmlNode styles, OfficeXmlNode properties, OfficeXmlNode paragraph) =>
            properties.WChild("vanish").OnOff() ?? StyleToggle(ToggleSources(styles, properties, properties.WChild("rStyle").WVal(),
                paragraph.WChild("pPr").WChild("pStyle").WVal(), paragraph), "vanish");

        private static List<OfficeXmlNode> StyleRunProperties(IEnumerable<OfficeXmlNode> chain) =>
            chain.Select(style => style.WChild("rPr")).Where(properties => !properties.IsNone).ToList();

        private static bool StyleToggle(List<List<OfficeXmlNode>> sources, string name) {
            if (First(sources[0], name).OnOff() is bool direct) return direct;
            bool defaults = First(sources[4], name).OnOff() == true;
            bool value = false;
            // A level that doesn't set the property takes the document default.
            for (int index = 1; index <= 3; index++) value ^= First(sources[index], name).OnOff() ?? defaults;
            return value;
        }

        // Equivalent attributes (left and start, right and end) are resolved within each source before the next
        // source in the cascade, so a direct start indent overrides a style's left indent.
        private static OfficeLength? TwipsAttribute(List<OfficeXmlNode> sources, string name, params string[] attributes) {
            foreach (OfficeXmlNode properties in sources) {
                OfficeXmlNode child = properties.WChild(name);
                if (!child.Exists) continue;
                foreach (string attribute in attributes) {
                    if (child.WAttr(attribute) is { } value) return Number(value) is int twips ? Twips(twips) : null;
                }
            }
            return null;
        }

        private static int? Number(string? value) =>
            int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int number) ? number : null;

        private static OfficeLength Twips(int twips) => OfficeLength.Emus((long)twips * 635);
    }

    public partial class WordParagraph {
        /// <summary>
        /// The formatting this paragraph and its run actually get, resolved through direct formatting, styles, the table
        /// style, the document defaults and the theme, as the PDF and HTML converters resolve it.
        /// </summary>
        public WordEffectiveFormatting EffectiveFormatting => new(this);
    }
}
