using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    /// <summary>What letters have besides their color. Runs with the same markup are painted together.</summary>
    private sealed class TextPaint {
        internal OfficeXmlNode Fill, Line, Effects, Placeholder;
        internal OfficeColor Color;
        internal string Key = string.Empty;

        internal bool HasLine => Line.Children().ToList().Any(child => child.NamespaceId == D && child.LocalName is "solidFill" or "gradFill" or "pattFill");

        /// <summary>Whether the letters are drawn as outlines. Other text stays text, with its effects below it.</summary>
        internal bool NeedsOutlines => HasLine || !Effects.Child(D, "innerShdw").IsNone;

        /// <summary>Whether the letters show one color where the file has a gradient, pattern or picture.</summary>
        internal bool HasSimplifiedFill => Fill.LocalName is "gradFill" or "pattFill" or "blipFill" || Line.Children().ToList().Any(child => child.Is(D, "gradFill") || child.Is(D, "pattFill"));
    }

    private static TextPaint? CreateTextPaint(PowerPointTextRun? run, PowerPointParagraph paragraph, PowerPointTextBox textBox) {
        if (run == null || string.IsNullOrWhiteSpace(run.Text) || !PowerPointEffectiveRunStyleResolver.TryResolveTextPaintForExport(run, paragraph, textBox,
                out OfficeXmlNode fill, out OfficeXmlNode line, out OfficeXmlNode effects, out OfficeXmlNode placeholder)) return null;
        string Markup(OfficeXmlNode node) => node.IsNone ? "-" : node.OuterXmlText();
        OfficeColor color = PowerPointEffectiveRunStyleResolver.ResolveShownTextColor(run, paragraph, textBox);
        return new TextPaint {
            Fill = fill, Line = line, Effects = effects, Placeholder = placeholder, Color = color, Key = color.ToHex() + color.A + Markup(fill) + Markup(line) + Markup(effects)
        };
    }

    /// <summary>
    /// Draws text with the lines and effects of its letters. Letters that are drawn as outlines stay in the text without
    /// a color, so it can still be selected and searched.
    /// </summary>
    /// <param name="layOut">Places the text with a color for each run, turned by the given transform, to show it or to give its shape to an effect.</param>
    /// <param name="runs">Runs of the text.</param>
    /// <param name="hasFonts">Whether the letters can be drawn in the fonts of the text.</param>
    /// <param name="textBox">Shape of the text.</param>
    /// <param name="width">Width of the frame.</param>
    /// <param name="height">Height of the frame.</param>
    /// <param name="frame">Turn of the text.</param>
    /// <param name="shapeRotation">How far the shape itself is turned, without the turn of the text inside it.</param>
    /// <param name="context">Surroundings of the shape.</param>
    private static OfficeDrawing AddTextPaint(Func<Func<OfficeRichTextRun, OfficeColor?>?, OfficeImageFrameTransform?, bool, OfficeDrawing> layOut, IReadOnlyList<OfficeRichTextRun> runs, bool hasFonts,
        PowerPointTextBox textBox, double width, double height, OfficeImageFrameTransform frame, double shapeRotation, PowerPointShapePaintContext context) {
        List<TextPaint> paints = runs.Where(run => run.Text.Length > 0).Select(run => run.Paint).OfType<TextPaint>().GroupBy(paint => paint.Key).Select(group => group.First()).ToList();
        if (paints.Count > 0 && !hasFonts) {
            AddUnsupportedShapeDiagnostic(context.Diagnostics, textBox, "Rendered PowerPoint text without the outlines, shadows or glows of its letters, because a font of the text is not available.",
                OfficeConversionLossKind.Approximation, "powerpoint-text-effects-approximated");
            paints.Clear();
        }
        PowerPointDrawnPart part = context.DrawnLetters;
        // Letters without a fill get the color of their outline there, which would hide what lies below them.
        if (part != PowerPointDrawnPart.All) paints.RemoveAll(static paint => paint.Fill.Is(D, "noFill"));
        if (paints.Count == 0) return part != PowerPointDrawnPart.All ? new OfficeDrawing(width, height) : layOut(null, frame, false);

        var below = new OfficeDrawing(width, height);
        var above = new OfficeDrawing(width, height);
        var outlined = new HashSet<string>();
        foreach (TextPaint paint in paints) {
            context.CancellationToken.ThrowIfCancellationRequested();
            bool Has(OfficeRichTextRun run) => (run.Paint as TextPaint)?.Key == paint.Key;
            if (paint.HasSimplifiedFill)
                AddUnsupportedShapeDiagnostic(context.Diagnostics, textBox, "Rendered PowerPoint letters in one color instead of their gradient, pattern or picture.",
                    OfficeConversionLossKind.Approximation, "powerpoint-text-effects-approximated");
            OfficeDrawing? letters = paint.NeedsOutlines
                ? CreateLetterOutlines(layOut(run => Has(run) ? OfficeColor.Black : null, null, true), paint, textBox, width, height, context) : null;
            if (letters != null) outlined.Add(paint.Key);
            else if (paint.NeedsOutlines)
                AddUnsupportedShapeDiagnostic(context.Diagnostics, textBox, "Rendered PowerPoint text in one color, without its outline or inner shadow.",
                    OfficeConversionLossKind.Approximation, "powerpoint-text-effects-approximated");
            OfficeDrawing body;
            if (letters == null) {
                if (paint.Effects.IsNone || paint.Effects.FirstChild.IsNone || part == PowerPointDrawnPart.OutlinedLetters) continue;
                body = layOut(run => Has(run) ? run.Color : null, frame, true);
            } else {
                body = new OfficeDrawing(width, height).AddDrawingForClippedRendering(letters, 0D, 0D, frame);
            }
            if (part == PowerPointDrawnPart.EffectsBelow && (paint.Effects.IsNone || paint.Effects.FirstChild.IsNone)) continue;
            AddDrawingEffects(letters == null ? below : above, body, null, paint.Effects, paint.Placeholder, textBox, width, height, shapeRotation, context,
                letters == null ? PowerPointDrawnPart.EffectsBelow : part == PowerPointDrawnPart.OutlinedLetters ? PowerPointDrawnPart.Body : part);
        }

        if (part != PowerPointDrawnPart.All) return below.AddDrawingForClippedRendering(above, 0D, 0D, null);
        OfficeDrawing text = outlined.Count == 0 ? layOut(null, frame, false)
            : layOut(run => run.Paint is TextPaint paint && outlined.Contains(paint.Key) ? OfficeColor.Transparent : run.Color, frame, false);
        return below.AddDrawingForClippedRendering(text, 0D, 0D, null).AddDrawingForClippedRendering(above, 0D, 0D, null);
    }

    /// <summary>A run in another color, or one that takes its place without showing anything.</summary>
    private static OfficeRichTextRun WithTextColor(OfficeRichTextRun run, OfficeColor? color, bool keepsHighlight) =>
        CopyRun(run, run.Text, run.FontSizePoints, color ?? OfficeColor.Transparent, keepsHighlight);

    /// <summary>Draws letters as shapes with their color and line. Returns null when a font has no outlines or nothing would show.</summary>
    private static OfficeDrawing? CreateLetterOutlines(OfficeDrawing letters, TextPaint paint, PowerPointTextBox textBox, double width, double height, PowerPointShapePaintContext context) {
        if (!OfficeDrawingRasterRenderer.TryCreateTextClip(letters, context.CancellationToken, out OfficeClipPath? outline) || outline == null) return null;
        double left = double.PositiveInfinity, top = double.PositiveInfinity, right = double.NegativeInfinity, bottom = double.NegativeInfinity;
        foreach (OfficePathCommand command in outline.Commands) {
            if (command.Kind == OfficePathCommandKind.Close) continue;
            left = Math.Min(left, command.Point.X); right = Math.Max(right, command.Point.X);
            top = Math.Min(top, command.Point.Y); bottom = Math.Max(bottom, command.Point.Y);
        }
        OfficeShape shape = OfficeShape.Path(outline.Commands);
        shape.FillRule = OfficeFillRule.NonZero;
        shape.StrokeWidth = 0D;
        // The text below already has the color that a transparent fill shows there.
        bool overText = context.DrawnLetters == PowerPointDrawnPart.OutlinedLetters;
        OfficeColor color = overText && paint.Fill.Is(D, "gradFill")
            ? LegacyPpt.Write.LegacyPptWriter.ReadAverageColor(paint.Fill, stop => ResolveEffectColor(stop, paint.Placeholder, textBox)) ?? paint.Color : paint.Color;
        if (!paint.Fill.Is(D, "noFill") && (!overText || color.A == byte.MaxValue)) shape.FillColor = color;
        if (paint.HasLine) ApplyLetterLine(shape, paint, textBox, context);
        if (!shape.FillColor.HasValue && !HasLine(shape)) return null;
        return new OfficeDrawing(width, height).AddDrawingForClippedRendering(new OfficeDrawing(Math.Max(0.01D, right - left), Math.Max(0.01D, bottom - top)).AddShapeForRendering(shape), left, top, null);
    }

    private static void ApplyLetterLine(OfficeShape target, TextPaint paint, PowerPointTextBox textBox, PowerPointShapePaintContext context) {
        // Where a gradient starts and ends over several letters is not known, so its first color stands for it.
        OfficeXmlNode color = paint.Line.Child(D, "solidFill");
        if (color.IsNone) color = paint.Line.Child(D, "gradFill").Child(D, "gsLst").Child(D, "gs");
        if (color.IsNone) color = paint.Line.Child(D, "pattFill").Child(D, "fgClr");
        target.StrokeColor = ResolveEffectColor(color, paint.Placeholder, textBox);
        if (target.StrokeColor == null) {
            AddUnsupportedShapeDiagnostic(context.Diagnostics, textBox, "Skipped the outline of PowerPoint letters because its color is not supported.", OfficeConversionLossKind.Approximation);
            return;
        }
        var outlines = new List<OfficeXmlNode> { paint.Line };
        target.StrokeWidth = ResolveOutlineWidth(outlines);
        ApplyStrokeLineCapAndJoin(target, outlines);
        ApplyStrokeDash(target, textBox, outlines, context.Diagnostics);
        if (paint.Line.Attribute("cmpd") is not (null or "sng"))
            AddUnsupportedShapeDiagnostic(context.Diagnostics, textBox, "Rendered the compound outline of PowerPoint letters as one solid line.",
                OfficeConversionLossKind.Approximation, "powerpoint-text-effects-approximated");
    }
}
