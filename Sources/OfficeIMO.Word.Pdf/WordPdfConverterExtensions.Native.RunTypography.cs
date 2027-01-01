using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private readonly record struct NativeResolvedTextStyle(
            bool Bold,
            OfficeTextDecorationStyle UnderlineStyle,
            bool Italic,
            OfficeTextDecorationStyle StrikeStyle,
            bool AllCaps,
            global::OfficeIMO.OfficeTextBaseline Baseline,
            double? FontSize,
            PdfCore.PdfStandardFont? Font,
            string? FontFamily,
            global::OfficeIMO.OfficeColor? Color,
            global::OfficeIMO.OfficeColor? BackgroundColor) {
            public bool SmallCaps { get; init; }
            public NativeTextSpacing TextSpacing { get; init; }
            /// <summary>Fonts for the run's non-ASCII characters, or null when its own font draws them all.</summary>
            public NativeScriptFonts? ScriptFonts { get; init; }
            /// <summary>The Latin fonts of a run whose text can be codes of a symbol font, also when that font isn't available.</summary>
            public NativeRunFontFamilies SymbolFonts { get; init; }
            public NativeTextSpacing ListMarkerTextSpacing { get; init; }
            /// <summary>The marker's inherited color, resolved without the run background it is not painted on.</summary>
            public global::OfficeIMO.OfficeColor? MarkerColor { get; init; }
            public double EffectiveFontSize { get; init; }
            public PdfCore.PdfTextRun ApplyTo(PdfCore.PdfTextRun run) => TextSpacing.ApplyTo(run, EffectiveFontSize);
            internal bool Underline => UnderlineStyle != OfficeTextDecorationStyle.None;
            internal bool Strike => StrikeStyle != OfficeTextDecorationStyle.None;
        }

        private static void AddNativeText(
            PdfCore.PdfParagraph builder,
            string text,
            WordParagraph paragraph,
            IReadOnlyList<WordTabStop> tabStops,
            ref int tabIndex,
            NativeDocumentDefaults nativeDefaults,
            NativeFontMap nativeFontMap) {
            NativeResolvedTextStyle style = ResolveNativeTextRunStyle(paragraph, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap);
            AddNativeCasedText(builder, text, style, tabStops, ref tabIndex);
            ResetNativeTextStyle(builder);
        }

        private static string ApplyNativeTextTransform(string text, WordParagraph paragraph, WordParagraph? fallback = null, NativeTableRunStyleDefaults tableRunStyleDefaults = default, NativeDocumentDefaults? nativeDefaults = null, NativeFontMap? nativeFontMap = null) {
            text = WordPaperText.NormalizeIdentifierBreaksForLayout(text);
            NativeResolvedTextStyle style = ResolveNativeTextRunStyle(paragraph, fallback, tableRunStyleDefaults, nativeDefaults, nativeFontMap);
            return style.AllCaps || style.SmallCaps ? text.ToUpperInvariant() : text;
        }

        private static void ApplyNativeTextStyle(PdfCore.PdfParagraph builder, WordParagraph paragraph, WordParagraph? fallback = null, NativeDocumentDefaults? nativeDefaults = null, NativeFontMap? nativeFontMap = null) =>
            ApplyNativeTextStyle(builder, ResolveNativeTextRunStyle(paragraph, fallback, nativeDefaults: nativeDefaults, nativeFontMap: nativeFontMap));

        private static void ApplyNativeTextStyle(PdfCore.PdfParagraph builder, NativeResolvedTextStyle style) {
            builder.RunDefaults.HorizontalTextScaling = style.TextSpacing.WidthPercentage ?? 100D;
            builder.RunDefaults.BaselineShift = style.TextSpacing.Position ?? 0D;
            builder.RunDefaults.Hyphenation = style.TextSpacing.Hyphenation;
            builder.RunDefaults.LineBreakRules = style.TextSpacing.LineBreakRules;
            builder.RunDefaults.Embedding = style.TextSpacing.RightToLeft == true ? new PdfCore.PdfTextEmbedding(true, false) : null;
            builder.RunDefaults.EffectReach = style.TextSpacing.Shadow?.ResolveReach(style.EffectiveFontSize) ?? default;
            builder.RunDefaults.OmitsEastAsianLeading = style.TextSpacing.OmitsEastAsianLeading;
            builder.RunDefaults.LineBoxFontSize = style.TextSpacing.LineBoxFontSize;
            builder.RunDefaults.Effects = style.TextSpacing.Shadow?.CreateEffects(style.EffectiveFontSize);
            builder.RunDefaults.CharacterSpacing = global::OfficeIMO.OfficeLength.Points(style.TextSpacing.CharacterSpacing ?? 0D);
            builder.RunDefaults.FeatureSettings = style.TextSpacing.ResolveFeatureSettings(style.EffectiveFontSize);
            builder.RunDefaults.Bold = style.Bold;
            builder.RunDefaults.Italic = style.Italic;
            builder.RunDefaults.UnderlineStyle = style.UnderlineStyle;
            builder.RunDefaults.StrikethroughStyle = style.StrikeStyle;
            builder.RunDefaults.Baseline = style.Baseline;
            if (style.FontSize.HasValue) {
                builder.RunDefaults.FontSize = global::OfficeIMO.OfficeLength.Points(style.FontSize.Value);
            }

            if (!string.IsNullOrWhiteSpace(style.FontFamily)) {
                builder.RunDefaults.FontFamily = style.FontFamily!; builder.RunDefaults.StandardFont = null;
            } else if (style.Font.HasValue) {
                builder.RunDefaults.StandardFont = style.Font.Value; builder.RunDefaults.FontFamily = null;
            }

            if (style.Color.HasValue) {
                builder.RunDefaults.Color = style.Color.Value;
            }

            if (style.BackgroundColor.HasValue) {
                builder.RunDefaults.BackgroundColor = style.BackgroundColor.Value;
            }
        }

        /// <summary>
        /// Bold, italic, caps and strikethrough switch between the character, paragraph and table style: two styles that both
        /// set one cancel out. A style that leaves it out takes the document default, and the run's own setting always wins.
        /// </summary>
        private static bool ResolveNativeToggle(bool? direct, bool? character, bool? paragraph, bool? table, bool? document) {
            bool unset = document == true;
            return direct ?? (character ?? unset) ^ (paragraph ?? unset) ^ (table ?? unset);
        }

        private static OfficeTextDecorationStyle ResolveNativeStrikeToggle(OfficeTextDecorationStyle? direct, OfficeTextDecorationStyle? character,
            OfficeTextDecorationStyle? paragraph, OfficeTextDecorationStyle? table, OfficeTextDecorationStyle? document) {
            OfficeTextDecorationStyle nearest = direct ?? character ?? paragraph ?? table ?? document ?? OfficeTextDecorationStyle.None;
            if (direct.HasValue || nearest == OfficeTextDecorationStyle.Double) return nearest;
            static bool? IsStruck(OfficeTextDecorationStyle? style) => style.HasValue ? style != OfficeTextDecorationStyle.None : null;
            return ResolveNativeToggle(null, IsStruck(character), IsStruck(paragraph), IsStruck(table), IsStruck(document))
                ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
        }

        private static NativeResolvedTextStyle ResolveNativeTextRunStyle(WordParagraph paragraph, WordParagraph? fallback = null, NativeTableRunStyleDefaults tableRunStyleDefaults = default, NativeDocumentDefaults? nativeDefaults = null, NativeFontMap? nativeFontMap = null) {
            WordParagraph styleSource = fallback ?? paragraph;
            NativeDocumentDefaults resolvedNativeDefaults = nativeDefaults ?? GetNativeDocumentDefaults(styleSource._document);
            NativeParagraphStyleDefaults styleDefaults = GetNativeParagraphStyleDefaults(styleSource, tableRunStyleDefaults);
            OfficeXmlNode runProperties = GetNativeRunProperties(paragraph);
            NativeCharacterStyleDefaults characterStyleDefaults = GetNativeCharacterStyleDefaults(paragraph._document, runProperties);
            OfficeXmlNode markerProperties = styleSource.Node().WChild("pPr").WChild("rPr");
            NativeCharacterStyleDefaults markerCharacterStyle = GetNativeCharacterStyleDefaults(styleSource._document, markerProperties);

            bool bold = ResolveNativeToggle(ReadNativeOnOff(runProperties.WChild("b")), characterStyleDefaults.Bold, styleDefaults.Bold, tableRunStyleDefaults.Bold, resolvedNativeDefaults.RunStyle.Bold);
            bool italic = ResolveNativeToggle(ReadNativeOnOff(runProperties.WChild("i")), characterStyleDefaults.Italic, styleDefaults.Italic, tableRunStyleDefaults.Italic, resolvedNativeDefaults.RunStyle.Italic);
            OfficeTextDecorationStyle? directUnderlineStyle = MapNativeUnderlineStyle(runProperties.WChild("u"));
            OfficeTextDecorationStyle underlineStyle = directUnderlineStyle ??
                characterStyleDefaults.UnderlineStyle ??
                styleDefaults.UnderlineStyle ??
                tableRunStyleDefaults.UnderlineStyle ??
                resolvedNativeDefaults.RunStyle.UnderlineStyle ??
                OfficeTextDecorationStyle.None;
            OfficeTextDecorationStyle strikeStyle = ResolveNativeStrikeToggle(MapNativeStrikeStyle(runProperties), characterStyleDefaults.StrikeStyle,
                styleDefaults.StrikeStyle, tableRunStyleDefaults.StrikeStyle, resolvedNativeDefaults.RunStyle.StrikeStyle);
            bool allCaps =
                ResolveNativeToggle(ReadNativeOnOff(runProperties.WChild("caps")), characterStyleDefaults.AllCaps, styleDefaults.AllCaps, tableRunStyleDefaults.AllCaps, resolvedNativeDefaults.RunStyle.AllCaps);
            bool smallCaps =
                ResolveNativeToggle(ReadNativeOnOff(runProperties.WChild("smallCaps")), characterStyleDefaults.SmallCaps, styleDefaults.SmallCaps, tableRunStyleDefaults.SmallCaps, resolvedNativeDefaults.RunStyle.SmallCaps);
            string? baselineToken =
                runProperties.WChild("vertAlign").WVal() ??
                characterStyleDefaults.Baseline ??
                styleDefaults.Baseline ??
                tableRunStyleDefaults.Baseline ?? resolvedNativeDefaults.RunStyle.Baseline;
            global::OfficeIMO.OfficeTextBaseline baseline = MapNativeTextBaseline(baselineToken);
            double? fontSize = paragraph.NativeFontSizePoints.HasValue && paragraph.NativeFontSizePoints.Value > 0
                ? paragraph.NativeFontSizePoints.Value
                : characterStyleDefaults.FontSize ?? styleDefaults.FontSize ?? tableRunStyleDefaults.FontSize;
            fontSize = ResolveNativeComplexScriptFontSize(fontSize, runProperties, characterStyleDefaults, styleDefaults, tableRunStyleDefaults, resolvedNativeDefaults);
            // The paragraph wrapper's first run supplies no formatting inheritance to sibling runs.
            PdfCore.PdfStandardFont? font = ResolveNativeTextRunFont(paragraph, characterStyleDefaults, styleDefaults, tableRunStyleDefaults, resolvedNativeDefaults, nativeFontMap);
            string? fontFamily = ResolveNativeTextRunFontFamily(paragraph, characterStyleDefaults, styleDefaults, tableRunStyleDefaults, resolvedNativeDefaults, nativeFontMap);

            bool colorDeclared = TryGetNativeRunColor(runProperties, paragraph._document, out global::OfficeIMO.OfficeColor? directColor);
            global::OfficeIMO.OfficeColor? color = colorDeclared
                ? directColor
                : ResolveNativeInheritedRunColor(characterStyleDefaults, styleDefaults, tableRunStyleDefaults, resolvedNativeDefaults);
            global::OfficeIMO.OfficeColor? background = MapNativeHighlight(
                WordConverterNodes.ResolveRunHighlightToken(paragraph, tableRunStyleDefaults.Highlight));
            global::OfficeIMO.OfficeColor? shading = ParseNativeColor(WordRunFormatting.ResolveRunShadingFillColorHex(paragraph));
            // Word doesn't weigh a highlight in a shape, whose text already has a color of its own.
            global::OfficeIMO.OfficeColor? backdrop = GetNativeTextShape(paragraph.Node()).IsNone ? background ?? shading : shading;
            background ??= shading;
            // A painted run highlight or shading is the nearest backdrop for automatic text. A list marker
            // inherits the color but not the run background, so it resolves against the paragraph backdrop.
            global::OfficeIMO.OfficeColor? paragraphAutomaticColor = color.HasValue ? null
                : ResolveNativeAutomaticTextColor(paragraph, declared: colorDeclared || GetHeadingLevel(styleSource) > 0);
            global::OfficeIMO.OfficeColor? markerColor = color ?? paragraphAutomaticColor;
            color ??= backdrop.HasValue ? ResolveNativeAutomaticTextColor(backdrop.Value) : paragraphAutomaticColor;
            // A run that declares the automatic color is drawn black, not in the paragraph's style color, which
            // the paragraph passes as its default.
            if (colorDeclared) color ??= global::OfficeIMO.OfficeColor.Black;
            // A heading passes its style color as the paragraph default; automatic runs must not inherit it.
            if (GetHeadingLevel(styleSource) > 0) {
                color ??= global::OfficeIMO.OfficeColor.Black;
                markerColor ??= global::OfficeIMO.OfficeColor.Black;
            }
            if (!resolvedNativeDefaults.ShapeGroupIsDrawn) {
                color = ResolveNativeGroupedHeaderFooterTextColor(paragraph, color);
                markerColor = ResolveNativeGroupedHeaderFooterTextColor(paragraph, markerColor);
            }

            NativeTextSpacing textSpacing = resolvedNativeDefaults.TextSpacing.Merge(tableRunStyleDefaults.TextSpacing)
                .Merge(styleDefaults.TextSpacing).Merge(characterStyleDefaults.TextSpacing).Merge(runProperties).Resolve(resolvedNativeDefaults.OpenTypeFeaturesEnabled);
            if (resolvedNativeDefaults.Hyphenation != null)
                textSpacing = textSpacing with { Hyphenation = resolvedNativeDefaults.Hyphenation.For(textSpacing, paragraph, styleSource, styleDefaults,
                    tableRunStyleDefaults.SuppressAutoHyphens) };
            NativeRunFontFamilies fontFamilies = ResolveNativeEffectiveFontFamilies(paragraph, characterStyleDefaults, styleDefaults, tableRunStyleDefaults, resolvedNativeDefaults);
            if (resolvedNativeDefaults.LineBreaks?.For(paragraph.Text, textSpacing.EastAsianLanguage, fontFamilies.EastAsia, HasNativeEastAsiaHint(paragraph, fontFamilies.EastAsia), nativeFontMap,
                    () => ResolveNativeParagraphSpacing(styleSource, styleDefaults, resolvedNativeDefaults, NativeTableStyleDefaults.Empty with {
                        ParagraphSpacing = new NativeParagraphSpacing { Kinsoku = tableRunStyleDefaults.Kinsoku }
                    })) is { } lineBreakRules)
                textSpacing = textSpacing with { LineBreakRules = lineBreakRules };
            if (nativeFontMap?.OmitsEastAsianLeading(fontFamily, IsNativeComplexScriptRun(paragraph, runProperties)) == true)
                textSpacing = textSpacing with { OmitsEastAsianLeading = true };
            return new NativeResolvedTextStyle(bold, underlineStyle, italic, strikeStyle, allCaps, baseline, fontSize, font, fontFamily, color, background) {
                SmallCaps = smallCaps,
                SymbolFonts = GetNativeSymbolFontFamilies(paragraph, fontFamilies),
                ScriptFonts = ResolveNativeScriptFonts(paragraph, fontFamilies, fontFamily, font, bold, italic, nativeFontMap),
                MarkerColor = markerColor,
                EffectiveFontSize = fontSize ?? nativeFontMap?.DefaultFontSize ?? resolvedNativeDefaults.FontSize,
                TextSpacing = textSpacing,
                // Numbering uses the paragraph mark, independently of the first body run.
                ListMarkerTextSpacing = resolvedNativeDefaults.TextSpacing.Merge(tableRunStyleDefaults.TextSpacing)
                    .Merge(styleDefaults.TextSpacing).Merge(markerCharacterStyle.TextSpacing).Merge(markerProperties).Resolve(resolvedNativeDefaults.OpenTypeFeaturesEnabled)
            };
        }

        private static bool TryGetNativeRunColor(OfficeXmlNode properties, WordDocument document, out global::OfficeIMO.OfficeColor? color) {
            OfficeXmlNode declaration = properties.WChild("color");
            color = ParseNativeColor(WordConverterNodes.ResolveColorHex(declaration, document));
            // An authored automatic color also stops inheritance.
            return declaration.Exists;
        }

        private static void ResetNativeTextStyle(PdfCore.PdfParagraph builder) {
            builder.RunDefaults.HorizontalTextScaling = 100D;
            builder.RunDefaults.CharacterSpacing = global::OfficeIMO.OfficeLength.Points(0D);
            builder.RunDefaults.BaselineShift = 0D;
            builder.RunDefaults.Hyphenation = null;
            builder.RunDefaults.LineBreakRules = null;
            builder.RunDefaults.Embedding = null;
            builder.RunDefaults.EffectReach = default;
            builder.RunDefaults.OmitsEastAsianLeading = false;
            builder.RunDefaults.LineBoxFontSize = 0D;
            builder.RunDefaults.Effects = null;
            builder.RunDefaults.FeatureSettings = global::OfficeIMO.Drawing.OfficeTextFeatureSettings.Default;
            builder.RunDefaults.Bold = false;
            builder.RunDefaults.Italic = false;
            builder.RunDefaults.UnderlineStyle = global::OfficeIMO.OfficeTextDecorationStyle.None;
            builder.RunDefaults.StrikethroughStyle = global::OfficeIMO.OfficeTextDecorationStyle.None;
            builder.RunDefaults.Baseline = global::OfficeIMO.OfficeTextBaseline.Normal;
            builder.RunDefaults.Color = null;
            builder.RunDefaults.FontSize = null;
            builder.RunDefaults.StandardFont = null;
            builder.RunDefaults.FontFamily = null;
            builder.RunDefaults.BackgroundColor = null;
        }

    }
}
