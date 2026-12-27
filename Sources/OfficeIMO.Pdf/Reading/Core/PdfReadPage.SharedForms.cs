using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    // Below these sizes a group for each place costs about as much as the shapes, and separate shapes stay editable.
    private const long MinimumRepeatedFormBytes = 256L * 1024L;
    private const int MinimumSharedFormElements = 16;

    /// <summary>
    /// Everything but the position that decides how the paths of a form look. The rendering intent, blend mode and soft
    /// mask are not part of it, because a form that changes them, or is drawn under them, is not shared.
    /// </summary>
    internal readonly record struct SharedFormKey(PdfStream Form, PdfDictionary? Resources, double A, double B, double C, double D,
        OfficeColor FillColor, PdfPageColorSpace FillColorSpace, double? FillOpacity,
        OfficeColor StrokeColor, PdfPageColorSpace StrokeColorSpace, double? StrokeOpacity,
        double StrokeWidth, OfficeStrokeDashStyle? DashStyle, PdfStrokeDashPattern? DashPattern,
        OfficeStrokeLineCap? LineCap, OfficeStrokeLineJoin? LineJoin, double? MiterLimit, OfficeIccRenderingIntent RenderingIntent);

    internal sealed class SharedForm {
        /// <summary>How much content was expanded for this form before its geometry is shared.</summary>
        internal long ExpandedBytes;
        internal bool IsPrepared;
        /// <summary>The paths of the form on a canvas of the size of its bounding box, or null when they are not worth sharing.</summary>
        internal OfficeDrawing? Drawing;
    }

    /// <summary>
    /// Draws a form that a page keeps repeating as a reference to one copy of its paths. A map can draw a symbol of a few
    /// thousand paths a thousand times, and separate paths for each of them would take gigabytes. Returns false when the
    /// form has to be expanded; <paramref name="placed"/> stays null when its place shows nothing.
    /// </summary>
    private bool TryPlaceSharedForm(PdfStream form, PdfDictionary? resources, PdfContentSource content, Matrix2D transform,
        double pageWidth, double pageHeight, PdfPageXObjectInvocation invocation, HashSet<PdfStream> activeForms,
        Type3GlyphBudget type3GlyphBudget, PdfTextClippingBudget invocationClipping, PdfTextClippingBudget patternClipping,
        int nestingDepth, PdfContentOrderKey orderPrefix, PageContentBudget budget, out OfficeDrawing? placed) {
        placed = null;
        if (!budget.DrawsEveryForm || budget.InsideKnockoutGroup || !budget.TryGetDecoded(form, out byte[] decoded) ||
            invocation.BlendMode != OfficeBlendMode.Normal || invocation.HasSoftMask || invocation.HasUnsupportedBlendMode ||
            invocation.HasUnsupportedPaintState || invocation.FillPattern != null || invocation.StrokePattern != null) return false;
        FormContents contents = GetFormContents(form, resources, budget);
        // A form that draws others can depend on which of them are already being drawn around it.
        if ((contents & ~(FormContents.Paint | FormContents.Forms)) != 0 ||
            (contents & FormContents.Forms) != 0 && activeForms.Count > 1) return false;
        if (!TryReadBox(form.Dictionary.Items.TryGetValue("BBox", out PdfObject? value) ? value : null, out (double X1, double Y1, double X2, double Y2) box) ||
            !TryGetFormBounds(transform, box, out double left, out double bottom, out double right, out double top)) return false;

        var key = new SharedFormKey(form, resources, transform.A, transform.B, transform.C, transform.D,
            invocation.FillColor, invocation.FillColorSpace, invocation.FillOpacity,
            invocation.StrokeColor, invocation.StrokeColorSpace, invocation.StrokeOpacity,
            invocation.StrokeWidth, invocation.StrokeDashStyle, invocation.StrokeDashPattern,
            invocation.StrokeLineCap, invocation.StrokeLineJoin, invocation.StrokeMiterLimit, invocation.RenderingIntent);
        SharedForm shared = budget.GetSharedForm(key);
        if (!shared.IsPrepared) {
            if (shared.ExpandedBytes < MinimumRepeatedFormBytes) {
                shared.ExpandedBytes += decoded.Length;
                return false;
            }
            shared.IsPrepared = true;
            var origin = new Matrix2D(transform.A, transform.B, transform.C, transform.D, transform.E - left, transform.F - bottom);
            OfficeDrawing drawing = CreateSharedFormDrawing(content, resources, origin, right - left, top - bottom, invocation, activeForms,
                type3GlyphBudget, invocationClipping, patternClipping, nestingDepth, orderPrefix, budget);
            if (drawing.Elements.Count >= MinimumSharedFormElements) shared.Drawing = drawing;
        }
        if (shared.Drawing == null) return false;

        PdfPageClipPath clip = invocation.ClipPath ?? PdfPageClipPath.Rectangle(0D, 0D, pageWidth, pageHeight);
        if (!TryFitClipToDrawing(clip, pageWidth, pageHeight, out PdfPageClipPath fitted) || !(fitted.Width > 0D) || !(fitted.Height > 0D)) return true;
        if (fitted.ToOfficeClipPath(fitted.X, fitted.Y) is not OfficeClipPath clipPath) return false;
        placed = new OfficeDrawing(pageWidth, pageHeight);
        placed.AddSharedDrawing(shared.Drawing, fitted.X, fitted.Y, clipPath, left - fitted.X, pageHeight - top - fitted.Y);
        return true;
    }

    private static bool TryGetFormBounds(Matrix2D transform, (double X1, double Y1, double X2, double Y2) box,
        out double left, out double bottom, out double right, out double top) {
        (double X, double Y) a = transform.Transform(box.X1, box.Y1), b = transform.Transform(box.X2, box.Y1),
            c = transform.Transform(box.X1, box.Y2), d = transform.Transform(box.X2, box.Y2);
        left = Math.Min(Math.Min(a.X, b.X), Math.Min(c.X, d.X));
        right = Math.Max(Math.Max(a.X, b.X), Math.Max(c.X, d.X));
        bottom = Math.Min(Math.Min(a.Y, b.Y), Math.Min(c.Y, d.Y));
        top = Math.Max(Math.Max(a.Y, b.Y), Math.Max(c.Y, d.Y));
        // Comparisons with NaN are false, so a transform without a finite result is refused.
        return right - left > 0D && right - left < 1e9D && top - bottom > 0D && top - bottom < 1e9D && Math.Abs(left) < 1e9D && Math.Abs(bottom) < 1e9D;
    }

    private OfficeDrawing CreateSharedFormDrawing(PdfContentSource content, PdfDictionary? resources, Matrix2D transform,
        double width, double height, PdfPageXObjectInvocation invocation, HashSet<PdfStream> activeForms,
        Type3GlyphBudget type3GlyphBudget, PdfTextClippingBudget invocationClipping, PdfTextClippingBudget patternClipping,
        int nestingDepth, PdfContentOrderKey orderPrefix, PageContentBudget budget) {
        var elements = new List<PdfPageDrawingElement>();
        CollectVisualPrimitivesAndForms(content, resources, transform, width, height,
            primitive => elements.Add(PdfPageDrawingElement.FromPrimitive(primitive, elements.Count)),
            activeForms, type3GlyphBudget: type3GlyphBudget,
            initialFillColor: invocation.FillColor, initialFillColorSpace: invocation.FillColorSpace, initialFillOpacity: invocation.FillOpacity,
            initialStrokeColor: invocation.StrokeColor, initialStrokeColorSpace: invocation.StrokeColorSpace, initialStrokeOpacity: invocation.StrokeOpacity,
            initialStrokeWidth: invocation.StrokeWidth, initialStrokeDashStyle: invocation.StrokeDashStyle, initialStrokeDashPattern: invocation.StrokeDashPattern,
            initialStrokeLineCap: invocation.StrokeLineCap, initialStrokeLineJoin: invocation.StrokeLineJoin,
            contentNestingDepth: nestingDepth + 1,
            type3GroupVisitor: (group, mapping, order, key, effect) => elements.Add(PdfPageDrawingElement.FromGroup(group, mapping, order, key, elements.Count).WithEffect(effect)),
            pageContentBudget: budget, invocationTextClippingBudget: invocationClipping, patternTextClippingBudget: patternClipping,
            contentOrderPrefix: orderPrefix, initialRenderingIntent: invocation.RenderingIntent,
            initialFillColorSelection: invocation.FillColorSelection, initialStrokeColorSelection: invocation.StrokeColorSelection,
            scaleStrokeWidthWithTransform: true, outlineStrokes: true, initialStrokeMiterLimit: invocation.StrokeMiterLimit);
        SortDrawingElements(elements);
        var drawing = new OfficeDrawing(width, height);
        foreach (PdfPageDrawingElement element in elements) {
            budget.CancellationToken.ThrowIfCancellationRequested();
            AddDrawingElementCore(drawing, height, element, invocationClipping, budget, allowRedundantPageClipRemoval: false, budget.CancellationToken);
        }
        return drawing;
    }

    /// <summary>Whether a group only places shared paths, which are painted straight into the page instead of on a surface of their own.</summary>
    private static bool IsPlacedSharedForm(OfficeDrawing group) =>
        group.Elements.Count == 1 && group.Elements[0] is OfficeDrawingGroup { SharesContent: true } &&
        !group.CompositesOverBackdrop && !group.KnocksOutEarlierElements;

    internal sealed partial class PageContentBudget {
        private Dictionary<SharedFormKey, SharedForm>? _sharedForms;

        internal SharedForm GetSharedForm(in SharedFormKey key) {
            _sharedForms ??= new();
            if (!_sharedForms.TryGetValue(key, out SharedForm? form)) _sharedForms.Add(key, form = new SharedForm());
            return form;
        }
    }
}
