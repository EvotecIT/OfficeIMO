using System.Globalization;
using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Emphasis marks are half the size of the text they mark.
    private const double EmphasisMarkScale = 0.5D;

    /// <summary>Space above and below a line for emphasis marks that do not fit into its leading.</summary>
    private (double Above, double Below) ResolveEmphasisSpace(InlineLine line, HtmlRenderBoxStyle paragraphStyle, double lineHeight, double baseline) {
        double above = 0D, below = 0D;
        foreach (InlineSegment segment in line.Segments) {
            HtmlRenderBoxStyle style = segment.Run.Style;
            if (style.TextPaint?.Emphasis == null || segment.Run.AtomicBlock != null || string.IsNullOrWhiteSpace(segment.Text)) continue;
            HtmlTextFaceMetrics? face = ResolveTextFaceMetrics(segment.Text, style);
            if (!IsUsableTextFaceMetrics(face)) continue;
            double mark = style.Font.Size * EmphasisMarkScale;
            double shift = style.BaselineOffset;
            if (PaintsEmphasisAbove(style.TextPaint, paragraphStyle.WritingMode)) above = Math.Max(above, face!.Value.BaselineOffset + mark - shift);
            else below = Math.Max(below, face!.Value.Height - face.Value.BaselineOffset + mark + shift);
        }
        return (above == 0D ? 0D : Math.Max(0D, above - baseline), below == 0D ? 0D : Math.Max(0D, below - (lineHeight - baseline)));
    }

    // Vertical lines are laid out horizontally and turned afterwards, so their top edge ends up on the right or the left.
    private static bool PaintsEmphasisAbove(HtmlRenderTextPaint paint, string writingMode) => writingMode switch {
        "vertical-rl" => !paint.EmphasisLeft,
        "vertical-lr" => paint.EmphasisLeft,
        _ => !paint.EmphasisUnder
    };

    private void AddTextEmphasis(ICollection<HtmlRenderVisual> visuals, IDictionary<IElement, List<HtmlRenderVisual>> ownedVisuals,
        HtmlInlineRun run, IElement? formattingContainer, IReadOnlyList<HtmlRenderVisual> textVisuals, string writingMode) {
        HtmlRenderBoxStyle style = run.Style;
        if (style.TextPaint is not { Emphasis: { } mark } paint) return;
        OfficeColor color = paint.EmphasisColor ?? style.Color;
        if (color.A == 0) return;
        bool vertical = IsVerticalWritingMode(writingMode), above = PaintsEmphasisAbove(paint, writingMode);
        double size = style.Font.Size * EmphasisMarkScale;
        foreach (HtmlRenderText text in textVisuals.OfType<HtmlRenderText>()) {
            List<double> centers = ResolveEmphasisCenters(text, style);
            if (centers.Count == 0) continue;
            double middle;
            if (vertical) {
                double reach = style.Font.Size / 2D + size / 2D;
                middle = text.Y + text.Height / 2D + (above ? -reach : reach);
            } else {
                HtmlTextFaceMetrics? face = ResolveTextFaceMetrics(text.Text, style);
                bool usable = IsUsableTextFaceMetrics(face);
                double ascent = usable ? face!.Value.BaselineOffset : style.Font.Size * 0.9D;
                double descent = usable ? face!.Value.Height - ascent : style.Font.Size * 0.22D;
                middle = text.Y + style.Font.Size + style.BaselineOffset + (above ? -ascent - size / 2D : descent + size / 2D);
            }
            ChargeLayoutOperations(centers.Count, run.Source ?? "text emphasis");
            if (mark.Shape == HtmlTextEmphasisShape.Text) AddTextMarks(text, centers, middle);
            else AddShapeMarks(text, centers, middle);
        }

        void Add(HtmlRenderVisual visual) => AddInlineOwnedVisual(visuals, ownedVisuals,
            visual.TranslateRelativePaint(run.PaintOffsetX, run.PaintOffsetY, visuals.Count), run.OwnerElement, formattingContainer);

        void AddTextMarks(HtmlRenderText text, List<double> centers, double middle) {
            OfficeFontInfo font = new OfficeFontInfo(style.Font.FamilyName, size, style.FontDescriptor,
                style.Font.Style & ~(OfficeFontStyle.Underline | OfficeFontStyle.Strikethrough));
            double width = Math.Max(0.01D, MeasureText(mark.Text, font, style.FontDescriptor));
            // Most marks are symbols whose shape is centred on the middle of a capital letter.
            double top = middle + size * (EstimatedCapHeightRatio / 2D - 1D);
            if (vertical) top = middle - size / 2D;
            var marks = new List<HtmlRenderVisual>(centers.Count);
            foreach (double center in centers) {
                marks.Add(new HtmlRenderText(mark.Text, center - width / 2D, top, width, size, font, color, OfficeAlignment.Left, size,
                    marks.Count, null, EmphasisSource(), null, layoutY: text.LayoutY, semanticNodeId: null, textAdvanceWidth: width, layoutHeight: text.LayoutHeight,
                    fontDescriptor: style.FontDescriptor, paintOnly: true)
                    .SetUnsynthesizedStyles(style.UnsynthesizedStyles));
            }
            // Marks are decoration: copied and searched text consists of the marked characters only.
            double left = marks.Min(item => item.X);
            Add(new HtmlRenderSemanticGroup(HtmlRenderSemanticGroupRole.Artifact, left, top, marks.Max(item => item.X + item.Width) - left, size,
                marks, visuals.Count, EmphasisSource()));
        }

        void AddShapeMarks(HtmlRenderText text, List<double> centers, double middle) {
            double left = centers.Min() - size / 2D, width = centers.Max() + size / 2D - left;
            List<OfficePathCommand> outlines = new(), fills = new();
            foreach (double center in centers) AppendEmphasisShape(mark, center - left, size / 2D, size, writingMode, outlines, fills);
            if (outlines.Count > 0) AddPath(outlines, stroked: true);
            if (fills.Count > 0) AddPath(fills, stroked: false);

            void AddPath(List<OfficePathCommand> commands, bool stroked) {
                OfficeShape shape = OfficeShape.Path(width, size, commands);
                shape.FillColor = stroked ? null : color;
                shape.StrokeColor = stroked ? color : null;
                shape.StrokeWidth = stroked ? size * 0.08D : 0D;
                Add(new HtmlRenderShape(shape, left, middle - size / 2D, visuals.Count, source: EmphasisSource(),
                    layoutY: text.LayoutY, layoutHeight: text.LayoutHeight));
            }
        }

        string EmphasisSource() => run.Source + ":text-emphasis";
    }

    /// <summary>Horizontal middle of every character that takes a mark; spaces and punctuation take none.</summary>
    private List<double> ResolveEmphasisCenters(HtmlRenderText text, HtmlRenderBoxStyle style) {
        var centers = new List<double>();
        if (string.IsNullOrWhiteSpace(text.Text)) return centers;
        IReadOnlyList<string> elements = OfficeTextElements.Split(text.Text);
        var widths = new double[elements.Count];
        double total = 0D;
        for (int index = 0; index < widths.Length; index++) total += widths[index] = Math.Max(0D, MeasureInlineText(elements[index], style));
        double advance = Math.Abs(text.TextAdvanceWidth ?? text.Width), scale = total > 0D ? advance / total : 0D;
        bool reversed = !text.BidiVisualOrderResolved && OfficeTextElements.ContainsRightToLeft(text.Text);
        double cursor = 0D;
        for (int index = 0; index < widths.Length; index++) {
            double width = widths[index] * scale, center = cursor + width / 2D;
            if (TakesEmphasisMark(elements[index])) centers.Add(text.X + (reversed ? advance - center : center));
            cursor += width;
        }
        return centers;
    }

    private static bool TakesEmphasisMark(string element) {
        if (element.Length == 0) return false;
        // Symbols that Unicode files under punctuation, but that are read as words.
        if ("#%\u2030\u2031\u066A\u0609\u060A&\u204A@\u00A7\u00B6\u2045\u2046\u3003".IndexOf(element[0]) >= 0) return true;
        return CharUnicodeInfo.GetUnicodeCategory(element, 0) is not (UnicodeCategory.SpaceSeparator or UnicodeCategory.LineSeparator
            or UnicodeCategory.ParagraphSeparator or UnicodeCategory.Control or UnicodeCategory.Format or UnicodeCategory.OtherNotAssigned
            or UnicodeCategory.ConnectorPunctuation or UnicodeCategory.DashPunctuation or UnicodeCategory.OpenPunctuation
            or UnicodeCategory.ClosePunctuation or UnicodeCategory.InitialQuotePunctuation or UnicodeCategory.FinalQuotePunctuation
            or UnicodeCategory.OtherPunctuation);
    }

    private static void AppendEmphasisShape(HtmlTextEmphasisMark mark, double centerX, double centerY, double size, string writingMode,
        List<OfficePathCommand> outlines, List<OfficePathCommand> fills) {
        List<OfficePathCommand> target = mark.Open ? outlines : fills;
        switch (mark.Shape) {
            case HtmlTextEmphasisShape.Dot:
                Circle(target, 0.13D);
                break;
            case HtmlTextEmphasisShape.Circle:
                Circle(target, mark.Open ? 0.29D : 0.27D);
                break;
            case HtmlTextEmphasisShape.DoubleCircle:
                Circle(outlines, 0.38D);
                Circle(target, 0.22D);
                break;
            case HtmlTextEmphasisShape.Triangle:
                target.Add(Move(0D, -0.37D));
                target.Add(Line(0.41D, 0.35D));
                target.Add(Line(-0.41D, 0.35D));
                target.Add(OfficePathCommand.Close());
                break;
            default:
                // A brush drop: a thin start at the top left that swells towards the bottom right.
                target.Add(Move(-0.32D, -0.3D));
                target.Add(Curve(-0.05D, -0.26D, 0.36D, 0.02D, 0.31D, 0.24D));
                target.Add(Curve(0.27D, 0.38D, 0.1D, 0.35D, 0.02D, 0.2D));
                target.Add(Curve(-0.07D, 0.03D, -0.2D, -0.15D, -0.32D, -0.3D));
                target.Add(OfficePathCommand.Close());
                break;
        }

        void Circle(List<OfficePathCommand> commands, double radius) {
            double control = radius * 0.5522847498307936D;
            commands.Add(Move(radius, 0D));
            commands.Add(Curve(radius, control, control, radius, 0D, radius));
            commands.Add(Curve(-control, radius, -radius, control, -radius, 0D));
            commands.Add(Curve(-radius, -control, -control, -radius, 0D, -radius));
            commands.Add(Curve(control, -radius, radius, -control, radius, 0D));
            commands.Add(OfficePathCommand.Close());
        }

        OfficePathCommand Move(double x, double y) => OfficePathCommand.MoveTo(Place(x, y).X, Place(x, y).Y);
        OfficePathCommand Line(double x, double y) => OfficePathCommand.LineTo(Place(x, y).X, Place(x, y).Y);
        OfficePathCommand Curve(double x1, double y1, double x2, double y2, double x, double y) =>
            OfficePathCommand.CubicBezierTo(Place(x1, y1).X, Place(x1, y1).Y, Place(x2, y2).X, Place(x2, y2).Y, Place(x, y).X, Place(x, y).Y);

        // Vertical text turns the line afterwards; turning the mark the other way first keeps it upright.
        OfficePoint Place(double x, double y) => writingMode switch {
            "vertical-rl" => new OfficePoint(centerX + y * size, centerY - x * size),
            "vertical-lr" => new OfficePoint(centerX - y * size, centerY + x * size),
            _ => new OfficePoint(centerX + x * size, centerY + y * size)
        };
    }
}
