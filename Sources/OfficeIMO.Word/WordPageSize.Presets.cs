using OfficeIMO.Drawing;

namespace OfficeIMO.Word {
    public partial class WordPageSize {
        /// <summary>Gets a preset's physical dimensions and printer paper code. Unknown returns null.</summary>
        internal static WordPageSizeDefinition? GetDefinition(WordPaperSize pageSize) => pageSize switch {
            WordPaperSize.Unknown => null,
            WordPaperSize.Letter => Letter,
            WordPaperSize.Legal => Legal,
            WordPaperSize.Statement => Statement,
            WordPaperSize.Executive => Executive,
            WordPaperSize.A3 => A3,
            WordPaperSize.A4 => A4,
            WordPaperSize.A5 => A5,
            WordPaperSize.A6 => A6,
            WordPaperSize.B5 => B5,
            WordPaperSize.Tabloid => Tabloid,
            WordPaperSize.B4Jis => B4Jis,
            WordPaperSize.Envelope9 => Envelope9,
            WordPaperSize.Envelope10 => Envelope10,
            WordPaperSize.CSheet => CSheet,
            WordPaperSize.EnvelopeDl => EnvelopeDl,
            WordPaperSize.EnvelopeC5 => EnvelopeC5,
            WordPaperSize.EnvelopeC4 => EnvelopeC4,
            WordPaperSize.EnvelopeB5 => EnvelopeB5,
            WordPaperSize.EnvelopeMonarch => EnvelopeMonarch,
            _ => throw new ArgumentOutOfRangeException(nameof(pageSize))
        };

        /// <summary>A3 paper, 297 × 420 millimeters.</summary>
        internal static WordPageSizeDefinition A3 { get; } = FromPhysicalSize(OfficePageSizes.A3, 8);
        /// <summary>A4 paper, 210 × 297 millimeters.</summary>
        internal static WordPageSizeDefinition A4 { get; } = FromPhysicalSize(OfficePageSizes.A4, 9);
        /// <summary>A5 paper, 148 × 210 millimeters.</summary>
        internal static WordPageSizeDefinition A5 { get; } = FromPhysicalSize(OfficePageSizes.A5, 11);
        /// <summary>A6 paper, 105 × 148 millimeters.</summary>
        internal static WordPageSizeDefinition A6 { get; } = FromPhysicalSize(OfficePageSizes.A6, 70);
        /// <summary>Executive paper, 7.25 × 10.5 inches.</summary>
        internal static WordPageSizeDefinition Executive { get; } = FromPhysicalSize(OfficePageSizes.Executive, 7);
        /// <summary>JIS B5 paper, 182 × 257 millimeters. This retains the established B5 preset.</summary>
        internal static WordPageSizeDefinition B5 { get; } = FromPhysicalSize(OfficePageSizes.B5Jis, 13);
        /// <summary>Statement paper, 5.5 × 8.5 inches.</summary>
        internal static WordPageSizeDefinition Statement { get; } = FromPhysicalSize(OfficePageSizes.Statement, 6);
        /// <summary>Legal paper, 8.5 × 14 inches.</summary>
        internal static WordPageSizeDefinition Legal { get; } = FromPhysicalSize(OfficePageSizes.Legal, 5);
        /// <summary>Letter paper, 8.5 × 11 inches.</summary>
        internal static WordPageSizeDefinition Letter { get; } = FromPhysicalSize(OfficePageSizes.Letter, 1);
        /// <summary>Tabloid paper, 11 × 17 inches.</summary>
        internal static WordPageSizeDefinition Tabloid { get; } = FromPhysicalSize(OfficePageSizes.Tabloid, 3);
        /// <summary>JIS B4 paper, 257 × 364 millimeters.</summary>
        internal static WordPageSizeDefinition B4Jis { get; } = FromPhysicalSize(OfficePageSizes.B4Jis, 12);
        /// <summary>Number 9 envelope, 3.875 × 8.875 inches.</summary>
        internal static WordPageSizeDefinition Envelope9 { get; } = FromPhysicalSize(OfficePageSizes.Envelope9, 19);
        /// <summary>Number 10 envelope, 4.125 × 9.5 inches.</summary>
        internal static WordPageSizeDefinition Envelope10 { get; } = FromPhysicalSize(OfficePageSizes.Envelope10, 20);
        /// <summary>C sheet, 17 × 22 inches.</summary>
        internal static WordPageSizeDefinition CSheet { get; } = FromPhysicalSize(OfficePageSizes.CSheet, 24);
        /// <summary>DL envelope, 110 × 220 millimeters.</summary>
        internal static WordPageSizeDefinition EnvelopeDl { get; } = FromPhysicalSize(OfficePageSizes.EnvelopeDl, 27);
        /// <summary>C5 envelope, 162 × 229 millimeters.</summary>
        internal static WordPageSizeDefinition EnvelopeC5 { get; } = FromPhysicalSize(OfficePageSizes.EnvelopeC5, 28);
        /// <summary>C4 envelope, 229 × 324 millimeters.</summary>
        internal static WordPageSizeDefinition EnvelopeC4 { get; } = FromPhysicalSize(OfficePageSizes.EnvelopeC4, 30);
        /// <summary>B5 envelope, 176 × 250 millimeters.</summary>
        internal static WordPageSizeDefinition EnvelopeB5 { get; } = FromPhysicalSize(OfficePageSizes.EnvelopeB5, 34);
        /// <summary>Monarch envelope, 3.875 × 7.5 inches.</summary>
        internal static WordPageSizeDefinition EnvelopeMonarch { get; } = FromPhysicalSize(OfficePageSizes.EnvelopeMonarch, 37);

        private static WordPageSizeDefinition FromPhysicalSize(OfficePageSize size, ushort paperCode) =>
            new WordPageSizeDefinition(
                checked((uint)Math.Round(size.Width.ToPoints() * 20D, MidpointRounding.AwayFromZero)),
                checked((uint)Math.Round(size.Height.ToPoints() * 20D, MidpointRounding.AwayFromZero)), paperCode);
    }
}
