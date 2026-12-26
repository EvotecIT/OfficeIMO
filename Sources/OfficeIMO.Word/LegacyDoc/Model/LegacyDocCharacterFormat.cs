namespace OfficeIMO.Word.LegacyDoc.Model {
    [Flags]
    internal enum LegacyDocCharacterFormatProperties {
        None = 0,
        Bold = 1 << 0,
        Italic = 1 << 1,
        Strike = 1 << 2,
        DoubleStrike = 1 << 3,
        Outline = 1 << 4,
        Shadow = 1 << 5,
        Emboss = 1 << 6,
        Imprint = 1 << 7,
        Hidden = 1 << 8,
        NoProof = 1 << 9,
        Caps = 1 << 10,
        SmallCaps = 1 << 11,
        VerticalPosition = 1 << 12,
        Underline = 1 << 13,
        Highlight = 1 << 14,
        FontSize = 1 << 15,
        Color = 1 << 16,
        FontFamily = 1 << 17,
        CharacterSpacing = 1 << 18,
        Language = 1 << 19,
        Kerning = 1 << 20,
        CharacterScale = 1 << 21
    }

    internal readonly struct LegacyDocCharacterFormat : IEquatable<LegacyDocCharacterFormat> {
        internal LegacyDocCharacterFormat(
            bool bold,
            bool italic,
            bool strike,
            bool doubleStrike,
            bool outline,
            bool shadow,
            bool emboss,
            bool imprint,
            bool hidden,
            bool noProof,
            LegacyDocCapsKind? caps,
            LegacyDocVerticalPositionKind? verticalPosition,
            LegacyDocUnderlineKind? underline,
            LegacyDocHighlightColorKind? highlight,
            int? fontSizeHalfPoints,
            string? colorHex,
            LegacyDocFontSet? fonts,
            int? characterSpacingTwips,
            string? language,
            string? eastAsiaLanguage,
            LegacyDocCharacterFormatProperties specified = LegacyDocCharacterFormatProperties.None,
            int? pictureDataOffset = null,
            LegacyDocRevision revision = default,
            int? kerningMinimumFontSizeHalfPoints = null,
            LegacyDocCharacterFormatProperties styleRelative = LegacyDocCharacterFormatProperties.None,
            LegacyDocCharacterFormatProperties styleInverted = LegacyDocCharacterFormatProperties.None,
            int? characterScalePercentage = null) {
            Bold = bold;
            Italic = italic;
            Strike = strike;
            DoubleStrike = doubleStrike;
            Outline = outline;
            Shadow = shadow;
            Emboss = emboss;
            Imprint = imprint;
            Hidden = hidden;
            NoProof = noProof;
            Caps = caps;
            VerticalPosition = verticalPosition;
            Underline = underline;
            Highlight = highlight;
            FontSizeHalfPoints = fontSizeHalfPoints;
            ColorHex = string.IsNullOrWhiteSpace(colorHex)
                ? null
                : Helpers.NormalizeOpenXmlColor(colorHex);
            Fonts = fonts;
            CharacterSpacingTwips = characterSpacingTwips;
            CharacterScalePercentage = characterScalePercentage;
            KerningMinimumFontSizeHalfPoints = kerningMinimumFontSizeHalfPoints;
            Language = language;
            EastAsiaLanguage = eastAsiaLanguage;
            Specified = specified;
            StyleRelative = styleRelative;
            StyleInverted = styleInverted;
            PictureDataOffset = pictureDataOffset;
            Revision = revision;
        }

        internal bool Bold { get; }

        internal bool Italic { get; }

        internal bool Strike { get; }

        internal bool DoubleStrike { get; }

        internal bool Outline { get; }

        internal bool Shadow { get; }

        internal bool Emboss { get; }

        internal bool Imprint { get; }

        internal bool Hidden { get; }

        internal bool NoProof { get; }

        internal LegacyDocCapsKind? Caps { get; }

        internal LegacyDocVerticalPositionKind? VerticalPosition { get; }

        internal LegacyDocUnderlineKind? Underline { get; }

        internal LegacyDocHighlightColorKind? Highlight { get; }

        internal int? FontSizeHalfPoints { get; }

        internal string? ColorHex { get; }

        internal LegacyDocFontSet? Fonts { get; }

        internal int? CharacterSpacingTwips { get; }

        internal int? CharacterScalePercentage { get; }

        internal int? KerningMinimumFontSizeHalfPoints { get; }

        internal string? Language { get; }

        internal string? EastAsiaLanguage { get; }

        internal int? PictureDataOffset { get; }

        internal LegacyDocRevision Revision { get; }

        internal LegacyDocCharacterFormatProperties Specified { get; }

        // DOC ToggleOperand 0x80 matches the current style; 0x81 inverts it.
        internal LegacyDocCharacterFormatProperties StyleRelative { get; }

        internal LegacyDocCharacterFormatProperties StyleInverted { get; }

        internal bool HasFormatting =>
            Bold
            || Italic
            || Strike
            || DoubleStrike
            || Outline
            || Shadow
            || Emboss
            || Imprint
            || Hidden
            || NoProof
            || Caps != null
            || VerticalPosition != null
            || Underline != null
            || Highlight != null
            || FontSizeHalfPoints != null
            || ColorHex != null
            || Fonts != null
            || CharacterSpacingTwips != null
            || CharacterScalePercentage != null
            || KerningMinimumFontSizeHalfPoints != null
            || Language != null
            || EastAsiaLanguage != null
            || PictureDataOffset != null
            || Revision.HasValue
            || Specified != LegacyDocCharacterFormatProperties.None;

        internal static LegacyDocCharacterFormat Default { get; } = new LegacyDocCharacterFormat(false, false, false, false, false, false, false, false, false, false, null, null, null, null, null, null, null, null, null, null);

        internal bool IsSpecified(LegacyDocCharacterFormatProperties property) {
            return (Specified & property) != 0;
        }

        /// <summary>Adds the fonts this format doesn't name.</summary>
        internal LegacyDocCharacterFormat WithDefaultFonts(LegacyDocFontSet? defaults) =>
            defaults == null ? this : WithFonts(LegacyDocFontSet.Merge(Fonts, defaults)!);

        internal LegacyDocCharacterFormat WithFonts(LegacyDocFontSet fonts) =>
            new LegacyDocCharacterFormat(Bold, Italic, Strike, DoubleStrike, Outline, Shadow, Emboss, Imprint,
                Hidden, NoProof, Caps, VerticalPosition, Underline, Highlight, FontSizeHalfPoints, ColorHex,
                fonts, CharacterSpacingTwips, Language, EastAsiaLanguage,
                Specified | LegacyDocCharacterFormatProperties.FontFamily, PictureDataOffset, Revision, KerningMinimumFontSizeHalfPoints, StyleRelative, StyleInverted, CharacterScalePercentage);

        public bool Equals(LegacyDocCharacterFormat other) {
            return Bold == other.Bold
                && Italic == other.Italic
                && Strike == other.Strike
                && DoubleStrike == other.DoubleStrike
                && Outline == other.Outline
                && Shadow == other.Shadow
                && Emboss == other.Emboss
                && Imprint == other.Imprint
                && Hidden == other.Hidden
                && NoProof == other.NoProof
                && Caps == other.Caps
                && VerticalPosition == other.VerticalPosition
                && Underline == other.Underline
                && Highlight == other.Highlight
                && FontSizeHalfPoints == other.FontSizeHalfPoints
                && string.Equals(ColorHex, other.ColorHex, StringComparison.OrdinalIgnoreCase)
                && Equals(Fonts, other.Fonts)
                && CharacterSpacingTwips == other.CharacterSpacingTwips
                && CharacterScalePercentage == other.CharacterScalePercentage
                && KerningMinimumFontSizeHalfPoints == other.KerningMinimumFontSizeHalfPoints
                && string.Equals(Language, other.Language, StringComparison.OrdinalIgnoreCase)
                && string.Equals(EastAsiaLanguage, other.EastAsiaLanguage, StringComparison.OrdinalIgnoreCase)
                && PictureDataOffset == other.PictureDataOffset
                && Revision.Equals(other.Revision)
                && Specified == other.Specified
                && StyleRelative == other.StyleRelative
                && StyleInverted == other.StyleInverted;
        }

        public override bool Equals(object? obj) {
            return obj is LegacyDocCharacterFormat other && Equals(other);
        }

        public override int GetHashCode() {
            int hash = 17;
            hash = (hash * 31) + Bold.GetHashCode();
            hash = (hash * 31) + Italic.GetHashCode();
            hash = (hash * 31) + Strike.GetHashCode();
            hash = (hash * 31) + DoubleStrike.GetHashCode();
            hash = (hash * 31) + Outline.GetHashCode();
            hash = (hash * 31) + Shadow.GetHashCode();
            hash = (hash * 31) + Emboss.GetHashCode();
            hash = (hash * 31) + Imprint.GetHashCode();
            hash = (hash * 31) + Hidden.GetHashCode();
            hash = (hash * 31) + NoProof.GetHashCode();
            hash = (hash * 31) + Caps.GetHashCode();
            hash = (hash * 31) + VerticalPosition.GetHashCode();
            hash = (hash * 31) + Underline.GetHashCode();
            hash = (hash * 31) + Highlight.GetHashCode();
            hash = (hash * 31) + FontSizeHalfPoints.GetHashCode();
            hash = (hash * 31) + StringComparer.OrdinalIgnoreCase.GetHashCode(ColorHex ?? string.Empty);
            hash = (hash * 31) + (Fonts?.GetHashCode() ?? 0);
            hash = (hash * 31) + CharacterSpacingTwips.GetHashCode();
            hash = (hash * 31) + CharacterScalePercentage.GetHashCode();
            hash = (hash * 31) + KerningMinimumFontSizeHalfPoints.GetHashCode();
            hash = (hash * 31) + StringComparer.OrdinalIgnoreCase.GetHashCode(Language ?? string.Empty);
            hash = (hash * 31) + StringComparer.OrdinalIgnoreCase.GetHashCode(EastAsiaLanguage ?? string.Empty);
            hash = (hash * 31) + PictureDataOffset.GetHashCode();
            hash = (hash * 31) + Revision.GetHashCode();
            hash = (hash * 31) + Specified.GetHashCode();
            hash = (hash * 31) + StyleRelative.GetHashCode();
            hash = (hash * 31) + StyleInverted.GetHashCode();
            return hash;
        }
    }
}
