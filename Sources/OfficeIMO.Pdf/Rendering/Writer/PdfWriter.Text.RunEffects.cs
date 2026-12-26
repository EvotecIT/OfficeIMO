using System.Text;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static readonly global::OfficeIMO.OfficeColor RunShadowColor = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.7D, 0.7D, 0.7D);

    /// <summary>A frame around the text of neighbouring runs on one line.</summary>
    private readonly record struct RunBorderBox(int Line, double Left, double Bottom, double Right, double Top, PdfRunEffects Effects);

    private static void AddRunBorder(ref List<RunBorderBox>? boxes, int line, double x, double y, double width, double height, PdfRunEffects effects) {
        if (width <= 0.001D || height <= 0.001D) return;
        boxes ??= new List<RunBorderBox>();
        // Bidirectional text can append to either side of the previous box.
        if (boxes.Count > 0 && boxes[boxes.Count - 1] is var previous && previous.Line == line && previous.Effects.HasSameBorder(effects) &&
            x <= previous.Right + 0.25D && x + width >= previous.Left - 0.25D) {
            boxes[boxes.Count - 1] = new RunBorderBox(line, Math.Min(previous.Left, x), Math.Min(previous.Bottom, y),
                Math.Max(previous.Right, x + width), Math.Max(previous.Top, y + height), effects);
            return;
        }
        boxes.Add(new RunBorderBox(line, x, y, x + width, y + height, effects));
    }

    /// <summary>Whether the space before a segment lies inside its frame. Before the first word of a run it belongs to the run before.</summary>
    private static bool FramesLeadingGap(List<RichSeg> line, int index) {
        RichSeg segment = line[index];
        return !segment.StartsRun || segment.Text.Length == 0 ||
            index > 0 && line[index - 1].Effects is { } previous && segment.Effects is { } effects && previous.HasSameBorder(effects);
    }

    private static void DrawRunBorders(StringBuilder sb, List<RunBorderBox> boxes, PdfCreateOptions options) {
        foreach (RunBorderBox box in boxes) {
            PdfPanelBorder side = box.Effects.CreateBorder();
            var style = new PdfPanelStyle { BorderColor = null, BorderWidth = global::OfficeIMO.OfficeLength.Zero,
                TopBorder = side, RightBorder = side, BottomBorder = side, LeftBorder = side };
            DrawPanelBorder(sb, style, box.Left, box.Bottom, box.Right - box.Left, box.Top - box.Bottom, grid: PaintGrid.For(options));
        }
    }

    /// <summary>Paints the gray copy that lies behind a shadowed run. It repeats the run's glyphs, so readers must skip it.</summary>
    private static void AppendRunShadow(StringBuilder sb, RichSeg segment, PdfTextShowCommand command, string fontResource, double fontSize,
        bool syntheticOblique, bool syntheticBold, double textRise, double x, double y) {
        double offset = fontSize * 0.045D;
        var content = new ContentStreamBuilder(sb).BeginText();
        content.TextMatrix(x + offset, y - offset).Font(fontResource, fontSize, syntheticOblique, syntheticBold: syntheticBold).FillColor(RunShadowColor);
        if (Math.Abs(textRise) > 0.0001D) content.TextRise(textRise);
        ApplyRichTextSpacing(content, segment.HorizontalTextScaling, segment.CharacterSpacing, 0D);
        content.ShowText(command, fontSize, textRise, true);
        ResetRichTextSpacing(content, segment.HorizontalTextScaling, segment.CharacterSpacing, 0D);
        if (Math.Abs(textRise) > 0.0001D) content.TextRise(0D);
        content.EndText();
    }
}
