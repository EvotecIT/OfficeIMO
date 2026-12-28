using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    // Line units and grid snapping inherit independently of the point-valued
    // spacing attributes. Keep them authored until the section is known.
    private readonly record struct NativeParagraphSpacing {
        public int? BeforeLines { get; init; }
        public int? AfterLines { get; init; }
        public bool? BeforeAuto { get; init; }
        public bool? AfterAuto { get; init; }
        public bool? SnapToGrid { get; init; }
        public bool? AutoSpaceLetters { get; init; }
        public bool? AutoSpaceDigits { get; init; }
        /// <summary>Whether lines keep the first and last characters the East Asian language asks for.</summary>
        public bool? Kinsoku { get; init; }
        /// <summary>Whether a punctuation mark can stand past the end of its line.</summary>
        public bool? OverflowPunctuation { get; init; }

        public NativeParagraphSpacing Inherit(NativeParagraphSpacing inherited) => new() {
            BeforeLines = BeforeLines ?? inherited.BeforeLines,
            AfterLines = AfterLines ?? inherited.AfterLines,
            BeforeAuto = BeforeAuto ?? inherited.BeforeAuto,
            AfterAuto = AfterAuto ?? inherited.AfterAuto,
            SnapToGrid = SnapToGrid ?? inherited.SnapToGrid,
            AutoSpaceLetters = AutoSpaceLetters ?? inherited.AutoSpaceLetters,
            AutoSpaceDigits = AutoSpaceDigits ?? inherited.AutoSpaceDigits,
            Kinsoku = Kinsoku ?? inherited.Kinsoku,
            OverflowPunctuation = OverflowPunctuation ?? inherited.OverflowPunctuation
        };

        public NativeParagraphSpacing Merge(OfficeXmlNode properties) {
            OfficeXmlNode spacing = properties.WChild("spacing");
            return new NativeParagraphSpacing {
                BeforeLines = ReadLineUnits(spacing.WAttr("beforeLines")),
                AfterLines = ReadLineUnits(spacing.WAttr("afterLines")),
                BeforeAuto = WordXml.ParseOnOff(spacing.WAttr("beforeAutospacing")),
                AfterAuto = WordXml.ParseOnOff(spacing.WAttr("afterAutospacing")),
                SnapToGrid = ReadNativeOnOff(properties.WChild("snapToGrid")),
                AutoSpaceLetters = ReadNativeOnOff(properties.WChild("autoSpaceDE")),
                AutoSpaceDigits = ReadNativeOnOff(properties.WChild("autoSpaceDN")),
                Kinsoku = ReadNativeOnOff(properties.WChild("kinsoku")),
                OverflowPunctuation = ReadNativeOnOff(properties.WChild("overflowPunct"))
            }.Inherit(this);
        }

        private static int? ReadLineUnits(string? value) =>
            int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int units) && units >= 0 ? units : null;
    }

    private static NativeParagraphSpacing ResolveNativeParagraphSpacing(WordParagraph paragraph,
        NativeParagraphStyleDefaults styles, NativeDocumentDefaults defaults, NativeTableStyleDefaults? table = null) {
        NativeParagraphSpacing spacing = styles.ParagraphSpacing.Inherit((table ?? NativeTableStyleDefaults.Empty).ParagraphSpacing.Inherit(defaults.ParagraphSpacing))
            .Merge(paragraph.Node().WChild("pPr"));
        return defaults.AddsParagraphSpacing ? spacing with { BeforeAuto = false, AfterAuto = false } : spacing;
    }

    private static (double? Before, double? After) ResolveNativeParagraphSpacingInLines(WordParagraph paragraph,
        NativeParagraphStyleDefaults styles, NativeDocumentDefaults defaults, NativeTableStyleDefaults? table = null) {
        NativeParagraphSpacing spacing = ResolveNativeParagraphSpacing(paragraph, styles, defaults, table);
        // Zero line units turn an inherited line-unit spacing off and leave the point value in charge.
        // Word uses the section's line-grid pitch even when this paragraph
        // disables snapping. Without an active grid one line unit is 12pt.
        double unit = GetNativeSectionLineGridPitch(paragraph, defaults.NoteContentSection) is > NativeUnspacedLineGridPitch and var pitch ? pitch : 12D;
        return (spacing.BeforeAuto != true && spacing.BeforeLines > 0 ? spacing.BeforeLines.Value / 100D * unit : null,
            spacing.AfterAuto != true && spacing.AfterLines > 0 ? spacing.AfterLines.Value / 100D * unit : null);
    }

    // A line grid without a line pitch keeps every line at its own height. A twip, the smallest pitch, does the same.
    private const double NativeUnspacedLineGridPitch = 1D / 20D;

    private static double? GetNativeSectionLineGridPitch(WordParagraph paragraph, WordSection? sourceSection = null) {
        OfficeXmlNode grid = (sourceSection ?? ResolveNativeFrameSourceParagraph(paragraph).GetBodySection())?.Node().WChild("docGrid") ?? default;
        return grid.WAttr("type") is { } type && type != "default"
            ? grid.WInt32("linePitch") is int pitch && pitch > 0 ? pitch / 20D : NativeUnspacedLineGridPitch : null;
    }

    private static bool RenderNativeDocumentStartSpacing(INativePdfFlow pdf, WordParagraph paragraph, double spacingBefore) {
        if (spacingBefore <= 0D || paragraph.Node() != paragraph._document.BodyNode().ModelDescendants("p").FirstOrDefault()) return false;
        // Word spacing values can combine with the section line grid into an
        // effectively unbounded number of empty column frames. Reject such
        // geometry before the PDF writer begins advancing through them.
        if (double.IsNaN(spacingBefore) || double.IsInfinity(spacingBefore) || spacingBefore > 1_000_000D)
            throw new InvalidDataException("Initial paragraph spacing exceeds the supported PDF layout range.");
        // Initial document spacing is authored content. Reserve it explicitly
        // so normal page/column breaks continue to suppress spacing at the top.
        pdf.Spacer(spacingBefore, leadsLine: true);
        return true;
    }

    /// <summary>The first paragraph of a header, a footer or a section keeps its spacing before, and its drawings are measured from above it.</summary>
    private static void KeepNativeAnchorsAbovePreservedSpacing(INativePdfFlow pdf, PdfCore.PdfParagraphStyle style) {
        if (style.AnchoredCanvas == null || pdf is not NativeSpacingCollapseFlow preserving ||
            preserving.EmitPreservedSpacingBefore(style.SpacingBefore.GetValueOrDefault().ToPoints()) is not double preserved) return;
        KeepNativeAnchorsAboveLeadingSpace(style, preserved);
        style.SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D);
    }

    /// <summary>
    /// Drawings are measured from above everything their paragraph puts before its text: the space reserved for the
    /// document's or a section's first paragraph, or the border above a paragraph and the spacing on either side of it.
    /// </summary>
    private static void KeepNativeAnchorsAboveLeadingSpace(PdfCore.PdfParagraphStyle style, double spacing) {
        if (spacing > 0D && style.AnchoredCanvas is { } canvas)
            style.AnchoredCanvas = new PdfCore.PdfCanvasBlock(canvas.Items) { SpaceAbove = canvas.SpaceAbove + spacing };
    }
}
