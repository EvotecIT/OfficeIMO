using System.Runtime.InteropServices;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        private const string NativeMacBalloonLabelFont = "Times New Roman";
        // The size of Word's built-in Balloon Text style, used when the document does not define it.
        private const double NativeBalloonTextSize = 9D;
        // The line of a font without line metrics.
        private const double NativeBalloonLineHeight = 1.2D;

        // Word for Windows writes text for a 600 dpi device, one glyph at a time, and positions in 1/3000 inch. Word for Mac
        // writes it for 300 dpi, but keeps each line's exact glyph spacing.
        private static readonly PdfCore.PdfTextPlacement NativeWindowsTextPlacement = new(72D / 600D, WholeAdvances: true, 72D / 3000D);
        private static readonly PdfCore.PdfTextPlacement NativeMacTextPlacement = new(72D / 300D, WholeAdvances: false);

        // Set this runtime switch to true to place text and lines exactly where the layout puts them, without Word's rounding.
        internal const string ExactPlacementSwitch = "OfficeIMO.Word.Pdf.UseExactPlacement";

        private static PdfCore.PdfTextPlacement? ResolveNativeTextPlacement(WordPdfExportOptions? options, WordDocument document) =>
            options?.UseExactPlacement ?? (AppContext.TryGetSwitch(ExactPlacementSwitch, out bool exact) && exact) ? null
                : !UsesNativeWindowsEdition(options) ? NativeMacTextPlacement
                : UsesModernNativeWordLayout(document) ? NativeWindowsTextPlacement with { RunBlocks = true } : NativeWindowsTextPlacement;

        private static bool UsesNativeWindowsEdition(WordPdfExportOptions? options) =>
            NativeMarkupPaneLayout.For(options?.WordEdition ?? WordPdfWordEdition.Automatic).IsWindows;

        /// <summary>
        /// The markup pane as one Word draws it, measured on its PDF export. The page shrinks so that the text column, the
        /// pane and its gutters fit the paper width, in steps of 1/<see cref="ScaleSteps"/>. Lengths are in page points
        /// before that scale.
        /// </summary>
        private sealed class NativeMarkupPaneLayout {
            private static readonly NativeMarkupPaneLayout Mac = new() {
                ScaleSteps = 300D, ScaleRounding = 0.35D, SheetAllowance = 278.1D, ContentLeft = 0.96D, PaneGap = 9.12D, PaneWidth = 257.28D,
                BalloonInset = 22.3D, BalloonWidth = 230.5D, BalloonFont = NativeMacBalloonLabelFont, BalloonPaddingX = 4.55D, BalloonPaddingTop = 2.1D, BalloonPaddingBottom = 2.1D,
                BalloonGap = 1D, ConnectorDash = 3D
            };

            private static readonly NativeMarkupPaneLayout Windows = new() {
                ScaleSteps = 600D, ScaleRounding = 0.45D, SheetAllowance = 266.225D, ContentLeft = 0D, PaneGap = 9.03D, PaneWidth = 257.4D,
                BalloonInset = 22.55D, BalloonWidth = 230.25D, BalloonFont = "Segoe UI", BalloonPaddingX = 4.45D, BalloonPaddingTop = 2.25D, BalloonPaddingBottom = 2.1D,
                BalloonGap = 1.15D, ConnectorDash = 1D, IsWindows = true
            };

            internal static NativeMarkupPaneLayout For(WordPdfWordEdition layout) => layout switch {
                WordPdfWordEdition.WordForWindows => Windows,
                WordPdfWordEdition.WordForMac => Mac,
                _ => RuntimeInformation.IsOSPlatform(OSPlatform.OSX) ? Mac : Windows
            };

            internal bool IsWindows { get; private init; }
            /// <summary>The length of the dashes and gaps between a comment and its balloon, in line widths.</summary>
            internal double ConnectorDash { get; private init; }
            /// <summary>
            /// The width of the lines from a comment to its balloon, before the page is shrunk to the given scale: Word for Windows
            /// keeps its thinnest line at every scale, and Word for Mac shrinks the line with the page.
            /// </summary>
            internal double GetConnectorWidth(double scale) => IsWindows ? 0.14D / scale : 0.24D;
            internal double ScaleSteps { get; private init; }
            /// <summary>The part of a step from which Word rounds the scale up.</summary>
            internal double ScaleRounding { get; private init; }
            internal double SheetAllowance { get; private init; }
            internal double ContentLeft { get; private init; }
            internal double PaneGap { get; private init; }
            internal double PaneWidth { get; private init; }
            internal double BalloonInset { get; private init; }
            internal double BalloonWidth { get; private init; }
            /// <summary>The font of the built-in Balloon Text style.</summary>
            internal string BalloonFont { get; private init; } = NativeMacBalloonLabelFont;
            internal double BalloonPaddingX { get; private init; }
            internal double BalloonPaddingTop { get; private init; }
            internal double BalloonPaddingBottom { get; private init; }
            internal double BalloonGap { get; private init; }

            /// <summary>
            /// The scale that fits the page's text column and the pane on the paper, and where the shrunk page starts below
            /// the top of the paper. Word centers the page before it rounds the scale to its steps.
            /// </summary>
            internal (double Scale, double Top) GetPagePlacement(double pageWidth, double pageHeight, double marginRight) {
                double fit = Math.Min(1D, Math.Max(0.05D, pageWidth / Math.Max(1D, pageWidth - marginRight + SheetAllowance)));
                double steps = ScaleSteps / 72D;
                return (Math.Floor(ScaleSteps * fit + ScaleRounding) / ScaleSteps, Math.Ceiling((pageHeight - fit * pageHeight) / 2D * steps - 1E-6) / steps);
            }
        }

        /// <summary>The font family and size Word writes balloons in: the document's Balloon Text style.</summary>
        private static (string FontFamily, double FontSize) GetNativeBalloonTextStyle(WordDocument document, string defaultFont) {
            OfficeXmlNode style = document.StylesNode().WElements("style").FirstOrDefault(candidate =>
                string.Equals(candidate.WChild("name").WVal(), "Balloon Text", StringComparison.OrdinalIgnoreCase));
            OfficeXmlNode run = style.WChild("rPr");
            string? family = GetNativeRunFontFamilies(document, run.WChild("rFonts")).Primary;
            return (string.IsNullOrWhiteSpace(family) ? defaultFont : family!,
                ParseNativeDefaultFontSize(run.WChild("sz").WVal()) ?? NativeBalloonTextSize);
        }
    }
}
