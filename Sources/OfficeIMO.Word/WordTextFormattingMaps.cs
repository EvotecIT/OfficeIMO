namespace OfficeIMO.Word {
    /// <summary>
    /// Word-specific ways to fill a justified or distributed line, set with <c>JustificationVariant</c> next to <c>Alignment</c>.
    /// </summary>
    public enum WordJustificationVariant {
        /// <summary>Justifies Arabic text with medium kashida elongation.</summary>
        MediumKashida,
        /// <summary>Justifies Arabic text with the longest kashida elongation.</summary>
        HighKashida,
        /// <summary>Justifies Arabic text with short kashida elongation.</summary>
        LowKashida,
        /// <summary>Distributes Thai text by adding space between characters.</summary>
        ThaiDistribute,
        /// <summary>Aligns numbers to the first tab stop, as Word's <c>numTab</c> alignment.</summary>
        NumericTab
    }

    /// <summary>Converts between Word's native formatting tokens and the shared Core formatting types.</summary>
    internal static class WordTextFormattingMaps {
        internal static OfficeAlignment ToOffice(WordParagraphAlignment value) => value switch {
            WordParagraphAlignment.Left => OfficeAlignment.Left,
            WordParagraphAlignment.Start => OfficeAlignment.Start,
            WordParagraphAlignment.Center => OfficeAlignment.Center,
            WordParagraphAlignment.Right => OfficeAlignment.Right,
            WordParagraphAlignment.End => OfficeAlignment.End,
            WordParagraphAlignment.Distribute or WordParagraphAlignment.ThaiDistribute => OfficeAlignment.Distribute,
            WordParagraphAlignment.NumTab => OfficeAlignment.Left,
            _ => OfficeAlignment.Justify
        };

        internal static WordJustificationVariant? Variant(WordParagraphAlignment value) => value switch {
            WordParagraphAlignment.MediumKashida => WordJustificationVariant.MediumKashida,
            WordParagraphAlignment.HighKashida => WordJustificationVariant.HighKashida,
            WordParagraphAlignment.LowKashida => WordJustificationVariant.LowKashida,
            WordParagraphAlignment.ThaiDistribute => WordJustificationVariant.ThaiDistribute,
            WordParagraphAlignment.NumTab => WordJustificationVariant.NumericTab,
            _ => null
        };

        internal static WordParagraphAlignment ToWord(OfficeAlignment alignment, WordJustificationVariant? variant) {
            switch (variant) {
                case WordJustificationVariant.MediumKashida: return WordParagraphAlignment.MediumKashida;
                case WordJustificationVariant.HighKashida: return WordParagraphAlignment.HighKashida;
                case WordJustificationVariant.LowKashida: return WordParagraphAlignment.LowKashida;
                case WordJustificationVariant.ThaiDistribute: return WordParagraphAlignment.ThaiDistribute;
                case WordJustificationVariant.NumericTab: return WordParagraphAlignment.NumTab;
            }
            return alignment switch {
                OfficeAlignment.Left => WordParagraphAlignment.Left,
                OfficeAlignment.Start => WordParagraphAlignment.Start,
                OfficeAlignment.Center => WordParagraphAlignment.Center,
                OfficeAlignment.Right => WordParagraphAlignment.Right,
                OfficeAlignment.End => WordParagraphAlignment.End,
                OfficeAlignment.Distribute => WordParagraphAlignment.Distribute,
                OfficeAlignment.Justify => WordParagraphAlignment.Both,
                _ => throw new ArgumentOutOfRangeException(nameof(alignment), alignment, "Unsupported alignment.")
            };
        }

        internal static OfficeAlignment ToOfficeAlignment(this WordParagraphAlignment value) => ToOffice(value);

        internal static OfficeTextDecorationStyle ToOffice(WordUnderlineStyle value) => value switch {
            WordUnderlineStyle.Single => OfficeTextDecorationStyle.Single,
            WordUnderlineStyle.Words => OfficeTextDecorationStyle.Words,
            WordUnderlineStyle.Double => OfficeTextDecorationStyle.Double,
            WordUnderlineStyle.Thick => OfficeTextDecorationStyle.Thick,
            WordUnderlineStyle.Dotted => OfficeTextDecorationStyle.Dotted,
            WordUnderlineStyle.DottedHeavy => OfficeTextDecorationStyle.DottedHeavy,
            WordUnderlineStyle.Dash => OfficeTextDecorationStyle.Dashed,
            WordUnderlineStyle.DashedHeavy => OfficeTextDecorationStyle.DashedHeavy,
            WordUnderlineStyle.DashLong => OfficeTextDecorationStyle.DashedLong,
            WordUnderlineStyle.DashLongHeavy => OfficeTextDecorationStyle.DashedLongHeavy,
            WordUnderlineStyle.DotDash => OfficeTextDecorationStyle.DotDash,
            WordUnderlineStyle.DashDotHeavy => OfficeTextDecorationStyle.DotDashHeavy,
            WordUnderlineStyle.DotDotDash => OfficeTextDecorationStyle.DotDotDash,
            WordUnderlineStyle.DashDotDotHeavy => OfficeTextDecorationStyle.DotDotDashHeavy,
            WordUnderlineStyle.Wave => OfficeTextDecorationStyle.Wavy,
            WordUnderlineStyle.WavyHeavy => OfficeTextDecorationStyle.WavyHeavy,
            WordUnderlineStyle.WavyDouble => OfficeTextDecorationStyle.WavyDouble,
            _ => OfficeTextDecorationStyle.None
        };

        internal static WordUnderlineStyle ToWord(OfficeTextDecorationStyle value) => value switch {
            OfficeTextDecorationStyle.None => WordUnderlineStyle.None,
            OfficeTextDecorationStyle.Single => WordUnderlineStyle.Single,
            OfficeTextDecorationStyle.Words => WordUnderlineStyle.Words,
            OfficeTextDecorationStyle.Double => WordUnderlineStyle.Double,
            OfficeTextDecorationStyle.Thick => WordUnderlineStyle.Thick,
            OfficeTextDecorationStyle.Dotted => WordUnderlineStyle.Dotted,
            OfficeTextDecorationStyle.DottedHeavy => WordUnderlineStyle.DottedHeavy,
            OfficeTextDecorationStyle.Dashed => WordUnderlineStyle.Dash,
            OfficeTextDecorationStyle.DashedHeavy => WordUnderlineStyle.DashedHeavy,
            OfficeTextDecorationStyle.DashedLong => WordUnderlineStyle.DashLong,
            OfficeTextDecorationStyle.DashedLongHeavy => WordUnderlineStyle.DashLongHeavy,
            OfficeTextDecorationStyle.DotDash => WordUnderlineStyle.DotDash,
            OfficeTextDecorationStyle.DotDashHeavy => WordUnderlineStyle.DashDotHeavy,
            OfficeTextDecorationStyle.DotDotDash => WordUnderlineStyle.DotDotDash,
            OfficeTextDecorationStyle.DotDotDashHeavy => WordUnderlineStyle.DashDotDotHeavy,
            OfficeTextDecorationStyle.Wavy => WordUnderlineStyle.Wave,
            OfficeTextDecorationStyle.WavyHeavy => WordUnderlineStyle.WavyHeavy,
            OfficeTextDecorationStyle.WavyDouble => WordUnderlineStyle.WavyDouble,
            _ => throw new ArgumentOutOfRangeException(nameof(value), value, "Word has no underline of this style.")
        };

        internal static OfficeTextBaseline ToOffice(WordVerticalTextPosition value) => value switch {
            WordVerticalTextPosition.Superscript => OfficeTextBaseline.Superscript,
            WordVerticalTextPosition.Subscript => OfficeTextBaseline.Subscript,
            _ => OfficeTextBaseline.Normal
        };

        internal static WordVerticalTextPosition ToWord(OfficeTextBaseline value) => value switch {
            OfficeTextBaseline.Superscript => WordVerticalTextPosition.Superscript,
            OfficeTextBaseline.Subscript => WordVerticalTextPosition.Subscript,
            _ => WordVerticalTextPosition.Baseline
        };

        internal static OfficeCapitalization ToOffice(WordCapsStyle value) => value switch {
            WordCapsStyle.Caps => OfficeCapitalization.AllCaps,
            WordCapsStyle.SmallCaps => OfficeCapitalization.SmallCaps,
            _ => OfficeCapitalization.None
        };

        internal static WordCapsStyle ToWord(OfficeCapitalization value) => value switch {
            OfficeCapitalization.AllCaps => WordCapsStyle.Caps,
            OfficeCapitalization.SmallCaps => WordCapsStyle.SmallCaps,
            _ => WordCapsStyle.None
        };

        internal static OfficeColorRole ToOffice(WordThemeColor value) => value switch {
            WordThemeColor.Dark1 or WordThemeColor.Text1 => OfficeColorRole.Text,
            WordThemeColor.Light1 or WordThemeColor.Background1 => OfficeColorRole.Background,
            WordThemeColor.Dark2 or WordThemeColor.Text2 => OfficeColorRole.TextMuted,
            WordThemeColor.Light2 or WordThemeColor.Background2 => OfficeColorRole.Background2,
            WordThemeColor.Accent1 => OfficeColorRole.Accent1,
            WordThemeColor.Accent2 => OfficeColorRole.Accent2,
            WordThemeColor.Accent3 => OfficeColorRole.Accent3,
            WordThemeColor.Accent4 => OfficeColorRole.Accent4,
            WordThemeColor.Accent5 => OfficeColorRole.Accent5,
            WordThemeColor.Accent6 => OfficeColorRole.Accent6,
            WordThemeColor.Hyperlink => OfficeColorRole.Hyperlink,
            WordThemeColor.FollowedHyperlink => OfficeColorRole.FollowedHyperlink,
            _ => OfficeColorRole.None
        };

        internal static WordThemeColor ToWord(OfficeColorRole value) => value switch {
            OfficeColorRole.Text => WordThemeColor.Text1,
            OfficeColorRole.Background => WordThemeColor.Background1,
            OfficeColorRole.TextMuted => WordThemeColor.Text2,
            OfficeColorRole.Background2 => WordThemeColor.Background2,
            OfficeColorRole.Accent1 => WordThemeColor.Accent1,
            OfficeColorRole.Accent2 => WordThemeColor.Accent2,
            OfficeColorRole.Accent3 => WordThemeColor.Accent3,
            OfficeColorRole.Accent4 => WordThemeColor.Accent4,
            OfficeColorRole.Accent5 => WordThemeColor.Accent5,
            OfficeColorRole.Accent6 => WordThemeColor.Accent6,
            OfficeColorRole.Hyperlink => WordThemeColor.Hyperlink,
            OfficeColorRole.FollowedHyperlink => WordThemeColor.FollowedHyperlink,
            OfficeColorRole.None => WordThemeColor.None,
            _ => throw new ArgumentOutOfRangeException(nameof(value), value, "Word themes have no colour for this role.")
        };
    }
}
