using System.Runtime.InteropServices;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private const string NativeMacBalloonLabelFont = "Times New Roman";
        // Word's built-in Balloon Text style, used when the document does not define it.
        private const string NativeBalloonTextFont = "Segoe UI";
        private const double NativeBalloonTextSize = 9D;

        // Word for Windows writes text for a 600 dpi device, one glyph at a time, and positions in 1/3000 inch. Word for Mac
        // writes it for 300 dpi, but keeps each line's exact glyph spacing.
        private static readonly PdfCore.PdfTextPlacement NativeWindowsTextPlacement = new(72D / 600D, WholeAdvances: true, 72D / 3000D);
        private static readonly PdfCore.PdfTextPlacement NativeMacTextPlacement = new(72D / 300D, WholeAdvances: false);

        // Set this runtime switch to true to place text and lines exactly where the layout puts them, without Word's rounding.
        internal const string ExactPlacementSwitch = "OfficeIMO.Word.Pdf.UseExactPlacement";

        private static PdfCore.PdfTextPlacement? ResolveNativeTextPlacement(WordPdfExportOptions? options, double pageWidth) =>
            options?.UseExactPlacement ?? (AppContext.TryGetSwitch(ExactPlacementSwitch, out bool exact) && exact) ? null
                : UsesNativeWindowsEdition(options) ? NativeWindowsTextPlacement with { PageWidth = pageWidth } : NativeMacTextPlacement;

        private static bool UsesNativeWindowsEdition(WordPdfExportOptions? options) =>
            NativeMarkupPaneLayout.For(options?.WordEdition ?? WordPdfWordEdition.Automatic).IsWindows;

        /// <summary>
        /// The markup pane as one Word draws it, measured on its PDF export. The page shrinks so that the text column, the
        /// pane and its gutters fit the paper width, in steps of 1/<see cref="ScaleSteps"/>. Lengths are in page points
        /// before that scale.
        /// </summary>
        private sealed class NativeMarkupPaneLayout {
            private static readonly NativeMarkupPaneLayout Mac = new() {
                ScaleSteps = 300D, SheetAllowance = 277.4D, ContentLeft = 0.96D, PaneGap = 9.12D, PaneWidth = 257.28D,
                BalloonInset = 22.3D, BalloonWidth = 230.5D, BalloonTextScale = 0.912D, BalloonPaddingX = 4.55D, BalloonPaddingY = 2.1D,
                BalloonGap = 1D
            };

            private static readonly NativeMarkupPaneLayout Windows = new() {
                ScaleSteps = 600D, SheetAllowance = 265.4D, ContentLeft = 0D, PaneGap = 9.03D, PaneWidth = 257.4D,
                BalloonInset = 22.55D, BalloonWidth = 230.25D, BalloonTextScale = 1D, BalloonPaddingX = 4.45D, BalloonPaddingY = 2.25D,
                BalloonGap = 1.1D, IsWindows = true
            };

            internal static NativeMarkupPaneLayout For(WordPdfWordEdition layout) => layout switch {
                WordPdfWordEdition.WordForWindows => Windows,
                WordPdfWordEdition.WordForMac => Mac,
                _ => RuntimeInformation.IsOSPlatform(OSPlatform.OSX) ? Mac : Windows
            };

            internal bool IsWindows { get; private init; }
            internal double ScaleSteps { get; private init; }
            internal double SheetAllowance { get; private init; }
            internal double ContentLeft { get; private init; }
            internal double PaneGap { get; private init; }
            internal double PaneWidth { get; private init; }
            internal double BalloonInset { get; private init; }
            internal double BalloonWidth { get; private init; }
            internal double BalloonTextScale { get; private init; }
            internal double BalloonPaddingX { get; private init; }
            internal double BalloonPaddingY { get; private init; }
            internal double BalloonGap { get; private init; }

            /// <summary>The scale that fits the page's text column and the pane on the paper.</summary>
            internal double GetPageScale(double pageWidth, double marginRight) {
                double sheet = Math.Max(1D, pageWidth - marginRight + SheetAllowance);
                double scale = Math.Floor(ScaleSteps * pageWidth / sheet) / ScaleSteps;
                return scale is > 0D and <= 1D ? scale : Math.Min(1D, Math.Max(0.05D, pageWidth / sheet));
            }
        }

        /// <summary>The font family and size Word for Windows writes balloons in: the document's Balloon Text style.</summary>
        private static (string FontFamily, double FontSize) GetNativeBalloonTextStyle(WordDocument document) {
            OfficeXmlNode style = document.StylesNode().WElements("style").FirstOrDefault(candidate =>
                string.Equals(candidate.WChild("name").WVal(), "Balloon Text", StringComparison.OrdinalIgnoreCase));
            OfficeXmlNode run = style.WChild("rPr");
            string? family = GetNativeRunFontFamilies(document, run.WChild("rFonts")).Primary;
            return (string.IsNullOrWhiteSpace(family) ? NativeBalloonTextFont : family!,
                ParseNativeDefaultFontSize(run.WChild("sz").WVal()) ?? NativeBalloonTextSize);
        }
    }
}
