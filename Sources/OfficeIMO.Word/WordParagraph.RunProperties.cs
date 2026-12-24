using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXmlEdits;

namespace OfficeIMO.Word {
    // Manages run property settings. Each member reads and edits the run properties through their element handle.
    public partial class WordParagraph {
        /// <summary>
        /// Gets or sets a value indicating whether the run is bold. Setting false explicitly overrides inherited bold.
        /// </summary>
        public bool Bold {
            get => ReadOnOff(RunPropertiesNode.Child(W, "b"));
            set => SetRunOnOffPair("b", "bCs", value);
        }

        /// <summary>
        /// Gets or sets a value indicating whether the run is italic. Setting false explicitly overrides inherited italic.
        /// </summary>
        public bool Italic {
            get => ReadOnOff(RunPropertiesNode.Child(W, "i"));
            set => SetRunOnOffPair("i", "iCs", value);
        }

        /// <summary>
        /// Gets or sets a value indicating whether the run is underlined. Setting <see langword="true"/> keeps an existing
        /// underline style or writes a single underline; setting <see langword="false"/> overrides inherited underlining.
        /// </summary>
        public bool Underline {
            get => UnderlineToken is { } style && style != WordUnderlineStyle.None;
            set => UnderlineToken = value ? (UnderlineToken is { } style && style != WordUnderlineStyle.None ? style : WordUnderlineStyle.Single) : WordUnderlineStyle.None;
        }

        /// <summary>
        /// Gets or sets the underline style for the run. <see cref="OfficeTextDecorationStyle.None"/> writes an explicit
        /// no-underline value; <see langword="null"/> removes the direct value.
        /// </summary>
        public OfficeTextDecorationStyle? UnderlineStyle {
            get => UnderlineToken is { } style ? WordTextFormattingMaps.ToOffice(style) : null;
            set => UnderlineToken = value == null ? null : WordTextFormattingMaps.ToWord(value.Value);
        }

        internal WordUnderlineStyle? UnderlineToken {
            get {
                string? token = ChildValue(RunPropertiesNode, "u");
                return token == null ? null : Token(WordUnderlineStyleTokens.TryParse(token, out WordUnderlineStyle style), style, token);
            }
            set {
                OfficeXmlNode properties = EditRunProperties();
                if (value == null) {
                    RemoveChild(properties, "u");
                    return;
                }
                // An existing underline keeps its other attributes, such as its colour.
                properties.GetOrAddChild(W, "u", WRPrView.Order).SetAttribute(W, "val", WordUnderlineStyleTokens.ToToken(value.Value));
            }
        }

        /// <summary>
        /// Gets or sets a value indicating whether spelling and grammar checks are disabled.
        /// </summary>
        public bool DoNotCheckSpellingOrGrammar {
            get => ReadOnOff(RunPropertiesNode.Child(W, "noProof"));
            set => SetRunToggle("noProof", value);
        }

        /// <summary>
        /// Gets or sets the signed physical character spacing. Null removes the local value.
        /// </summary>
        public OfficeLength? CharacterSpacing {
            get => int.TryParse(ChildValue(RunPropertiesNode, "spacing"), System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture, out int twips) ? OfficeLength.Emus((long)twips * 635) : null;
            set {
                int? nativeSpacing = value.HasValue ? checked((int)value.Value.ToTwips()) : (int?)null;
                SetRunValue("spacing", nativeSpacing?.ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
        }

        /// <summary>
        /// Gets or sets a value indicating whether the run is struck through.
        /// </summary>
        public bool Strikethrough {
            get => StrikethroughStyle != OfficeTextDecorationStyle.None;
            set {
                if (!value || !Strikethrough) StrikethroughStyle = value ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
            }
        }

        /// <summary>Single, double or absent strike-through on the current run.</summary>
        public OfficeTextDecorationStyle StrikethroughStyle {
            get => DoubleStrikethrough ? OfficeTextDecorationStyle.Double
                : ReadOnOff(RunPropertiesNode.Child(W, "strike")) ? OfficeTextDecorationStyle.Single : OfficeTextDecorationStyle.None;
            set {
                switch (value) {
                    case OfficeTextDecorationStyle.Single: SetRunToggle("strike", true); break;
                    case OfficeTextDecorationStyle.Double: SetRunToggle("dstrike", true); break;
                    case OfficeTextDecorationStyle.None:
                        SetRunToggle("strike", false);
                        SetRunToggle("dstrike", false);
                        break;
                    default: throw new ArgumentOutOfRangeException(nameof(value));
                }
            }
        }

        /// <summary>
        /// Gets or sets a value indicating whether the run has a double strikethrough.
        /// </summary>
        internal bool DoubleStrikethrough {
            get => ReadOnOff(RunPropertiesNode.Child(W, "dstrike"));
            set => SetRunToggle("dstrike", value);
        }

        /// <summary>
        /// Gets or sets a value indicating whether the run text is outlined.
        /// </summary>
        public bool Outline {
            get => ReadOnOff(RunPropertiesNode.Child(W, "outline"));
            set => SetRunToggle("outline", value);
        }

        /// <summary>
        /// Gets or sets a value indicating whether the run has a shadow effect.
        /// </summary>
        public bool Shadow {
            get => ReadOnOff(RunPropertiesNode.Child(W, "shadow"));
            set => SetRunToggle("shadow", value);
        }

        /// <summary>
        /// Gets or sets a value indicating whether the run is embossed.
        /// </summary>
        public bool Emboss {
            get => ReadOnOff(RunPropertiesNode.Child(W, "emboss"));
            set => SetRunToggle("emboss", value);
        }

        /// <summary>
        /// Gets or sets the font size in points with Word's native half-point precision.
        /// Values finer than half a point are rounded away from zero to the nearest representable size.
        /// </summary>
        public global::OfficeIMO.OfficeLength? FontSize {
            get => NativeFontSizePoints is double points ? global::OfficeIMO.OfficeLength.Points(points) : null;
            set => NativeFontSizePoints = value?.ToPoints();
        }

        /// <summary>
        /// Gets or sets the font size of complex-script text, such as Arabic or Hebrew, in points with Word's native
        /// half-point precision. <see cref="FontSize"/> applies to other text.
        /// </summary>
        public global::OfficeIMO.OfficeLength? FontSizeComplexScript {
            get => ReadHalfPoints("szCs") is double points ? global::OfficeIMO.OfficeLength.Points(points) : null;
            set => WriteHalfPoints("szCs", value?.ToPoints());
        }

        /// <summary>Gets or sets native point values without a whole-EMU round trip.</summary>
        internal double? NativeFontSizePoints {
            get => ReadHalfPoints("sz");
            set => WriteHalfPoints("sz", value);
        }

        private double? ReadHalfPoints(string name) =>
            int.TryParse(ChildValue(RunPropertiesNode, name), System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture, out int halfPoints) ? halfPoints / 2D : null;

        private void WriteHalfPoints(string name, double? value) {
            string? halfPoints = null;
            if (value != null) {
                if (double.IsNaN(value.Value) || double.IsInfinity(value.Value) || value.Value < 0D || value.Value > int.MaxValue / 2D) {
                    throw new ArgumentOutOfRangeException(nameof(value));
                }
                halfPoints = checked((int)Math.Round(value.Value * 2D, MidpointRounding.AwayFromZero)).ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
            SyncPageNumberFormatting(SetRunValue(name, halfPoints), name);
        }

        /// <summary>
        /// Gets or sets the text color using <see cref="OfficeIMO.OfficeColor"/>.
        /// </summary>
        public OfficeIMO.OfficeColor? Color {
            get {
                OfficeXmlNode color = RunPropertiesNode.Child(W, "color");
                return color.IsNone ? null : WordRunColor.Read(color.Attribute(W, "themeColor"), color.HasAttribute(W, "themeTint"),
                    color.HasAttribute(W, "themeShade"), color.Attribute(W, "val"));
            }
            set {
                if (value != null && value.Value.IsThemeRole) {
                    SetRunColor(value.Value);
                } else {
                    RunColorValue = value?.ToRgbHex() ?? string.Empty;
                }
            }
        }

        /// <summary>
        /// Gets or sets the native run colour value (hexadecimal or <c>auto</c>); empty removes it.
        /// </summary>
        internal string RunColorValue {
            get => ChildValue(RunPropertiesNode, "color") ?? string.Empty;
            set {
                OfficeXmlNode properties = EditRunProperties();
                if (value != string.Empty) {
                    OfficeXmlNode color = ReplaceChild(properties, "color", WRPrView.Order);
                    string? normalized = Helpers.NormalizeOpenXmlColor(value);
                    if (normalized != null) color.SetAttribute(W, "val", normalized);
                } else {
                    RemoveChild(properties, "color");
                }
                SyncPageNumberFormatting(properties, "color");
            }
        }

        /// <summary>
        /// Gets or sets the theme colour role applied to the run, so the text follows changes to the document theme.
        /// </summary>
        public OfficeColorRole? ThemeColor {
            get => ThemeColorToken is { } color ? WordTextFormattingMaps.ToOffice(color) : null;
            set => ThemeColorToken = value == null ? null : WordTextFormattingMaps.ToWord(value.Value);
        }

        internal WordThemeColor? ThemeColorToken {
            get {
                OfficeXmlNode color = RunPropertiesNode.Child(W, "color");
                string? token = color.IsNone ? null : color.Attribute(W, "themeColor");
                return token == null ? null : Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordThemeColor parsed), parsed, token);
            }
            set {
                if (OwnedModel == null) throw new ObjectDisposedException(nameof(WordDocument));
                // w:val is required; it caches the theme colour for applications that ignore the theme. A fresh
                // element replaces any previous colour, tint and shade.
                string? token = value?.ToOpenXmlToken();
                string? cached = token == null ? null : WordRunFormatting.ResolveThemeColorHex(token, null, null, _document) ?? "auto";
                OfficeXmlNode properties = EditRunProperties();
                if (token == null) {
                    RemoveChild(properties, "color");
                    return;
                }
                ReplaceChild(properties, "color", WRPrView.Order, cached!).SetAttribute(W, "themeColor", token);
            }
        }

        /// <summary>
        /// Gets or sets the highlight color applied to the run.
        /// </summary>
        public WordHighlightColor? Highlight {
            get {
                string? token = ChildValue(RunPropertiesNode, "highlight");
                return token == null ? null : Token(WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordHighlightColor color), color, token);
            }
            set {
                // Clearing the highlight leaves a run without properties as it is.
                if (value == null) {
                    if (!RunPropertiesNode.Child(W, "highlight").IsNone) RemoveChild(EditRunProperties(), "highlight");
                    return;
                }
                ReplaceChild(EditRunProperties(), "highlight", WRPrView.Order, value.Value.ToOpenXmlToken());
            }
        }

        /// <summary>
        /// Gets or sets the capitalization style for the run.
        /// </summary>
        public OfficeCapitalization Capitalization {
            get => WordTextFormattingMaps.ToOffice(CapsStyle);
            set => CapsStyle = WordTextFormattingMaps.ToWord(value);
        }

        internal WordCapsStyle CapsStyle {
            get {
                OfficeXmlNode properties = RunPropertiesNode;
                return ReadOnOff(properties.Child(W, "caps")) ? WordCapsStyle.Caps
                    : ReadOnOff(properties.Child(W, "smallCaps")) ? WordCapsStyle.SmallCaps : WordCapsStyle.None;
            }
            set {
                OfficeXmlNode properties = EditRunProperties();
                if (value == WordCapsStyle.Caps) ReplaceChild(properties, "caps", WRPrView.Order);
                else RemoveChild(properties, "caps");
                if (value == WordCapsStyle.SmallCaps) ReplaceChild(properties, "smallCaps", WRPrView.Order);
                else RemoveChild(properties, "smallCaps");
            }
        }

        /// <summary>
        /// FontFamily gets and sets the FontFamily of a WordParagraph.
        /// To make sure that FontFamily works correctly on special characters
        /// we change the RunFonts.Ascii and RunFonts.HighAnsi, EastAsia and ComplexScript properties
        /// If you want to set different FontFamily for HighAnsi, EastAsia and ComplexScript
        /// please use FontFamilyHighAnsi, FontFamilyEastAsia or FontFamilyComplexScript
        /// in proper order (to overwrite given FontFamily)
        /// </summary>
        public string? FontFamily {
            get => RunFont("ascii");
            set {
                OfficeXmlNode properties = EditRunProperties();
                OfficeXmlNode fonts = properties.GetOrAddChild(W, "rFonts", WRPrView.Order);
                if (string.IsNullOrEmpty(value)) {
                    fonts.RemoveAttribute(W, "ascii");
                } else {
                    // The other scripts get the same font, which special characters usually need.
                    fonts.SetAttribute(W, "ascii", value!);
                    fonts.SetAttribute(W, "hAnsi", value!);
                    fonts.SetAttribute(W, "eastAsia", value!);
                    fonts.SetAttribute(W, "cs", value!);
                }
                SyncPageNumberFormatting(properties, "rFonts");
            }
        }

        /// <summary>
        /// Gets or sets the HighAnsi font family.
        /// </summary>
        public string? FontFamilyHighAnsi {
            get => RunFont("hAnsi");
            set => SetRunFont("hAnsi", value);
        }

        /// <summary>
        /// Gets or sets the East Asia font family.
        /// </summary>
        public string? FontFamilyEastAsia {
            get => RunFont("eastAsia");
            set => SetRunFont("eastAsia", value);
        }

        /// <summary>
        /// Gets or sets the complex script font family.
        /// </summary>
        public string? FontFamilyComplexScript {
            get => RunFont("cs");
            set => SetRunFont("cs", value);
        }

        /// <summary>
        /// Gets or sets the language applied to the run.
        /// </summary>
        public string? Language {
            get => ChildValue(RunPropertiesNode, "lang");
            set {
                OfficeXmlNode properties = EditRunProperties();
                if (string.IsNullOrWhiteSpace(value)) {
                    RemoveChild(properties, "lang");
                    return;
                }
                // A language sets the main, East Asian and right-to-left languages of an existing or new element.
                string language = value!.Trim();
                OfficeXmlNode element = properties.GetOrAddChild(W, "lang", WRPrView.Order);
                element.SetAttribute(W, "val", language);
                element.SetAttribute(W, "eastAsia", language);
                element.SetAttribute(W, "bidi", language);
            }
        }

        /// <summary>
        /// Gets or sets the character style applied to the run. A style outside <see cref="WordCharacterStyle"/>, such as
        /// Hyperlink or a custom style, reads as null; <see cref="CharacterStyleId"/> holds its identifier.
        /// </summary>
        public WordCharacterStyle? CharacterStyle {
            get {
                string? styleId = ChildValue(RunPropertiesNode, "rStyle");
                return string.IsNullOrEmpty(styleId) ? null : WordCharacterStyleIds.GetStyle(styleId!);
            }
            set => ApplyCharacterStyleId(value == null ? null : WordCharacterStyleIds.ToStringStyle(value.Value));
        }

        /// <summary>
        /// Gets or sets the style identifier applied to the run.
        /// </summary>
        public string? CharacterStyleId {
            get => ChildValue(RunPropertiesNode, "rStyle");
            set => ApplyCharacterStyleId(value);
        }

        // ---- Shared edits ------------------------------------------------------------------------------------------

        private void SetRunOnOffPair(string name, string complexScriptName, bool value) {
            OfficeXmlNode properties = EditRunProperties();
            string token = value ? "true" : "false";
            ReplaceChild(properties, name, WRPrView.Order, token);
            ReplaceChild(properties, complexScriptName, WRPrView.Order, token);
        }

        // On adds a fresh element without a value; off removes it.
        private void SetRunToggle(string name, bool value) {
            OfficeXmlNode properties = EditRunProperties();
            if (value) {
                if (name == "strike") RemoveChild(properties, "dstrike");
                if (name == "dstrike") RemoveChild(properties, "strike");
                ReplaceChild(properties, name, WRPrView.Order);
            } else RemoveChild(properties, name);
        }

        // A value replaces the element; null removes it. Returns the run properties.
        private OfficeXmlNode SetRunValue(string name, string? value) {
            OfficeXmlNode properties = EditRunProperties();
            if (value == null) RemoveChild(properties, name);
            else ReplaceChild(properties, name, WRPrView.Order, value);
            return properties;
        }

        private string? RunFont(string attribute) {
            OfficeXmlNode properties = RunPropertiesNode;
            if (properties.IsNone) return null;
            OfficeXmlNode fonts = properties.Child(W, "rFonts");
            return fonts.IsNone ? null : fonts.Attribute(W, attribute);
        }

        private void SetRunFont(string attribute, string? value) {
            OfficeXmlNode fonts = EditRunProperties().GetOrAddChild(W, "rFonts", WRPrView.Order);
            if (string.IsNullOrEmpty(value)) fonts.RemoveAttribute(W, attribute);
            else fonts.SetAttribute(W, attribute, value!);
        }

        /// <summary>
        /// Applies a character style, adding its definition first when the document lacks it or what it depends on.
        /// Clearing removes the run's style.
        /// </summary>
        private void ApplyCharacterStyleId(string? styleId) {
            if (string.IsNullOrEmpty(styleId)) {
                RemoveChild(EditRunProperties(), "rStyle");
                return;
            }
            _document?.EnsureStyleDefinition(styleId!);
            EditRunProperties().GetOrAddChild(W, "rStyle", WRPrView.Order).SetAttribute(W, "val", styleId);
        }
    }
}
