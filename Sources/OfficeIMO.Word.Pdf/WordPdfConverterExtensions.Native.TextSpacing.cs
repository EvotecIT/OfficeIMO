using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private readonly record struct NativeTextSpacing(double? WidthPercentage, double? CharacterSpacing,
            double? KerningMinimumFontSize = null, string? LigatureSetting = null, double? Position = null) {
            /// <summary>The proofing language, which selects hyphenation patterns.</summary>
            public string? Language { get; init; }
            /// <summary>Whether the text is left out of proofing, which Word never hyphenates; it inherits apart from the language.</summary>
            public bool? NoProof { get; init; }
            public PdfCore.PdfTextHyphenation? Hyphenation { get; init; }
            /// <summary>The East Asian proofing language, which keeps some characters off the start of a line.</summary>
            public string? EastAsianLanguage { get; init; }
            public PdfCore.PdfTextLineBreakRules? LineBreakRules { get; init; }
            /// <summary>Whether the text is marked as right-to-left.</summary>
            public bool? RightToLeft { get; init; }
            public NativeTextShadow? Shadow { get; init; }
            /// <summary>Whether the font adds no East Asian leading here, although it is an East Asian one.</summary>
            public bool OmitsEastAsianLeading { get; init; }
            /// <summary>The stated size of text set smaller than it, such as small capitals, whose line box Word measures at that size, or 0.</summary>
            public double LineBoxFontSize { get; init; }

            public NativeTextSpacing Merge(OfficeXmlNode properties) => Merge(new NativeTextSpacing(
                ReadNativeCharacterScale(properties.WChild("w")),
                WordXml.ParseInt32(properties.WChild("spacing").WVal()) / 20D,
                WordXml.ParseUInt32(properties.WChild("kern").WVal()) / 2D,
                ReadNativeLigatureSetting(properties),
                ReadNativeTextPosition(properties.WChild("position"))) {
                    Language = properties.WChild("lang").WVal(), EastAsianLanguage = properties.WChild("lang").WAttr("eastAsia"),
                    NoProof = ReadNativeOnOff(properties.WChild("noProof")), RightToLeft = ReadNativeOnOff(properties.WChild("rtl")),
                    Shadow = ReadNativeTextShadow(properties)
                });

            public NativeTextSpacing Merge(NativeTextSpacing overrides) => new(
                overrides.WidthPercentage ?? WidthPercentage,
                overrides.CharacterSpacing ?? CharacterSpacing,
                overrides.KerningMinimumFontSize ?? KerningMinimumFontSize,
                overrides.LigatureSetting ?? LigatureSetting,
                overrides.Position ?? Position) {
                    Language = overrides.Language ?? Language, EastAsianLanguage = overrides.EastAsianLanguage ?? EastAsianLanguage,
                    NoProof = overrides.NoProof ?? NoProof, RightToLeft = overrides.RightToLeft ?? RightToLeft,
                    Shadow = overrides.Shadow ?? Shadow
                };

            public NativeTextSpacing Resolve(bool openTypeFeaturesEnabled = true) => new(WidthPercentage ?? 100D, CharacterSpacing ?? 0D,
                KerningMinimumFontSize, openTypeFeaturesEnabled ? LigatureSetting : LigatureSetting == null ? null : "none", Position ?? 0D) {
                    Language = Language, EastAsianLanguage = EastAsianLanguage, NoProof = NoProof, RightToLeft = RightToLeft,
                    Shadow = Shadow
                };

            // Word uses half-points for the minimum size; zero explicitly disables
            // kerning. Missing formatting inherits, and an entirely absent setting
            // leaves Word kerning disabled, independently of the PDF shaper default.
            public OfficeTextFeatureSettings ResolveFeatureSettings(double fontSize) {
                string? setting = LigatureSetting;
                bool all = setting == "all";
                bool Enabled(string name) => all || setting?.IndexOf(name, StringComparison.OrdinalIgnoreCase) >= 0;
                return OfficeTextFeatureSettings.Default.With("kern",
                        KerningMinimumFontSize is > 0D && fontSize >= KerningMinimumFontSize.Value ? 1 : 0)
                    .With("liga", Enabled("standard") ? 1 : 0)
                    .With("clig", Enabled("contextual") ? 1 : 0)
                    .With("dlig", Enabled("discretional") ? 1 : 0)
                    .With("hlig", Enabled("historical") ? 1 : 0);
            }

            public PdfCore.PdfTextRun ApplyTo(PdfCore.PdfTextRun run, double defaultFontSize) {
                double width = WidthPercentage ?? 100D;
                double spacing = CharacterSpacing ?? 0D;
                if (run.HorizontalTextScaling != width) run = run.WithHorizontalTextScaling(width);
                if ((run.CharacterSpacing.ToPoints()) != spacing) run = run.WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(spacing));
                run = run.WithFeatureSettings(ResolveFeatureSettings((run.FontSize?.ToPoints()) ?? defaultFontSize));
                // w:position raises or lowers the glyphs, and the line grows by what reaches past its box. Inline objects take it as their baseline.
                if (run.InlineElement == null) {
                    run.BaselineShift = Position ?? 0D;
                    if (Shadow is { } shadow) {
                        double shadowFontSize = run.FontSize?.ToPoints() ?? defaultFontSize;
                        (double above, double below) = shadow.ResolveReach(shadowFontSize);
                        run.ScriptLineBox = run.ScriptLineBox.WithEffectReach(run.Text, above, below);
                        run.Effects = shadow.CreateEffects(shadowFontSize);
                    }
                    if (OmitsEastAsianLeading) run.ScriptLineBox = run.ScriptLineBox with { OmitsEastAsianLeading = true };
                    if (LineBoxFontSize > 0D) run.ScriptLineBox = run.ScriptLineBox with { FontSize = LineBoxFontSize };
                    if (Hyphenation != null) run.Hyphenation = Hyphenation;
                    if (LineBreakRules != null) run.LineBreakRules = LineBreakRules;
                    if (RightToLeft == true) run.Embedding = new PdfCore.PdfTextEmbedding(true, false);
                }
                return run;
            }
        }

        /// <summary>The soft shadow of Office text effects: its blur, how far it falls below and right of the text, in points, and its color.</summary>
        private readonly record struct NativeTextShadow(double Blur, double Drop, double Shift, OfficeColor? Color) {
            /// <summary>
            /// How far the shadow makes the font's line box reach up and down. Word draws a shadow at its stated size only under
            /// 72-point text and a smaller one under smaller text, and counts it as a part of the text it falls from.
            /// The curve follows heights measured in Word at twelve font sizes; Word does not document its own.
            /// </summary>
            public (double Above, double Below) ResolveReach(double fontSize) {
                double scale = ResolveScale(fontSize);
                return (Math.Max(0D, Blur - Drop) * scale, Math.Max(0D, Blur + Drop) * scale);
            }

            private static double ResolveScale(double fontSize) => fontSize > 0D ? Math.Pow(fontSize / 72D, 0.69D) : 0D;

            /// <summary>The painted shadow, which Word makes smaller under smaller text by the same curve.</summary>
            public PdfCore.PdfRunEffects? CreateEffects(double fontSize) => Color is not { A: > 0 } color ? null
                : new PdfCore.PdfRunEffects { SoftShadow = new PdfCore.PdfRunSoftShadow(Shift * ResolveScale(fontSize), Drop * ResolveScale(fontSize), Blur * ResolveScale(fontSize), color) };
        }

        private static NativeTextShadow? ReadNativeTextShadow(OfficeXmlNode properties) {
            // The Word dialog stops at 100 points of blur and 200 points of distance.
            static double Points(string? value, double limit) => WordXml.ParseInt64(value) is long emus && emus > 0L ? Math.Min(limit, emus / 12700D) : 0D;
            OfficeXmlNode shadow = properties.Elements(WordXml.W14, "shadow").LastOrDefault();
            if (shadow.IsNone) return null;
            double angle = (WordXml.ParseInt64(shadow.Attr(WordXml.W14, "dir")) ?? 0L) % 21600000L / 60000D * Math.PI / 180D;
            double distance = Points(shadow.Attr(WordXml.W14, "dist"), 200D);
            return new NativeTextShadow(Points(shadow.Attr(WordXml.W14, "blurRad"), 100D), distance * Math.Sin(angle), distance * Math.Cos(angle),
                ReadNativeTextEffectColor(shadow));
        }

        /// <summary>The color of an Office text effect. Its alpha states how transparent the effect is, unlike that of a drawing.</summary>
        private static OfficeColor? ReadNativeTextEffectColor(OfficeXmlNode effect) {
            OfficeXmlNode source = effect.Child(WordXml.W14, "srgbClr");
            OfficeColor color;
            if (source.Exists) {
                if (OfficeDrawingColorTransforms.ParseRgb(source.Attr(WordXml.W14, "val")) is not { } stated) return null;
                color = stated;
            } else {
                source = effect.Child(WordXml.W14, "schemeClr");
                if (source.IsNone || source.Attr(WordXml.W14, "val") is not { } scheme ||
                    !GetNativeDrawingThemeColors(effect).TryGetValue(scheme, out color)) return null;
            }
            var transforms = new OfficeDrawingColorTransforms(color);
            double opacity = 1D;
            foreach (OfficeXmlNode transform in source.Children()) {
                string? value = transform.Attr(WordXml.W14, "val");
                if (transform.LocalName == "alpha") opacity = 1D - Math.Max(0D, Math.Min(100000D, WordXml.ParseInt64(value) ?? 0L)) / 100000D;
                else transforms.Apply(transform.LocalName, value);
            }
            OfficeColor result = transforms.Result;
            return OfficeColor.FromRgba(result.R, result.G, result.B, (byte)Math.Round(opacity * 255D));
        }

        private static string? ReadNativeLigatureSetting(OfficeXmlNode properties) {
            // Read by name: some run-property containers, including loaded
            // document defaults, keep this extension as an unknown element.
            OfficeXmlNode ligatures = properties.Elements(WordXml.W14, "ligatures").LastOrDefault();
            return ligatures.Attr(WordXml.W14, "val");
        }

        /// <summary>Raised (positive) or lowered text, from signed half-points to points.</summary>
        private static double? ReadNativeTextPosition(OfficeXmlNode position) =>
            int.TryParse(position.WVal(), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int halfPoints)
                ? halfPoints / 2D : null;

        private static double? ReadNativeCharacterScale(OfficeXmlNode scale) {
            // Word ignores a character scale outside 1 to 600 percent and draws the text at normal width.
            if (WordXml.ParseInt64(scale.WVal()) is not long value || value < 1 || value > 600) return null;
            return value;
        }

        private static PdfCore.PdfTextRun CopyNativeTextSpacing(PdfCore.PdfTextRun source, PdfCore.PdfTextRun target) =>
            target.WithSpacingFrom(source).WithFeatureSettings(source.FeatureSettings);

        private static NativeTextSpacing ResolveNativeListMarkerTextSpacing(WordDocumentTraversal.ListInfo info, NativeTextSpacing inherited) {
            if (info.MarkerCharacterScale is < 1 or > 600)
                throw new InvalidOperationException("Word character width must be between 1 and 600 percent.");
            // Native Word leaves numbering labels unkerned, including labels
            // whose numbering level or paragraph mark explicitly enables kern.
            return inherited.Merge(new NativeTextSpacing(info.MarkerCharacterScale, info.MarkerCharacterSpacingTwips / 20D,
                0D)).Resolve();
        }
    }
}
