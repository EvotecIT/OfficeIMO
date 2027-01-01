using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    private bool _rootInvocationsFromStrictTextDecode;

    // The paint flags of a complete text pass, for a page whose visible color spaces need the separate pass.
    private PdfPageInvokedResourceNames? _rootPaintOperators;

    /// <summary>
    /// Collects a bounded set of completely visible ordinary stroke centres through the
    /// canonical content/form parser. Uncertain paint or clipping leaves text inference
    /// in charge; an intersection with the page alone cannot prove a complete ruling.
    /// </summary>
    internal IReadOnlyList<PdfTableRuling> GetTableRulings(PdfUnderstandingPageContext context) =>
        GetTableRulings(context, out _);

    /// <summary>
    /// Distinguishes ordinary ruling evidence from the painted-row recovery
    /// profile, which repairs incomplete cells while preserving equivalent text
    /// tables' inferred continuation geometry.
    /// </summary>
    internal IReadOnlyList<PdfTableRuling> GetTableRulings(PdfUnderstandingPageContext context, out bool canRefineExistingGeometry) =>
        CollectTableRulings(context, collectLattice: false, out canRefineExistingGeometry, out _);

    /// <summary>
    /// Collects the strict ruling profile and, in the same content pass, the painted borders lattice recovery
    /// reads (see <see cref="LatticeRulingCollector"/>).
    /// </summary>
    internal IReadOnlyList<PdfTableRuling> GetTableRulings(PdfUnderstandingPageContext context, out bool canRefineExistingGeometry,
        out IReadOnlyList<PdfTableRuling> latticeRulings) =>
        CollectTableRulings(context, collectLattice: true, out canRefineExistingGeometry, out latticeRulings);

    private bool HasCachedStrictRulingRejection() {
        if (Volatile.Read(ref _rootPaintOperators) is { } paint && !CanRecoverStrictRulings(paint)) return true;
        lock (RootInvokedResourceNamesSync) {
            return _rootInvocationsFromStrictTextDecode &&
                _rootInvokedResourceNames is { IsComplete: true } invoked &&
                !CanRecoverStrictRulings(invoked);
        }
    }

    // The strict profile reads only the page's own paths. An object or inline image may cover them.
    private static bool CanRecoverStrictRulings(PdfPageInvokedResourceNames invoked) =>
        invoked.HasVectorPaint && !invoked.HasObjectPaint;

    [ThreadStatic] private static List<PdfTableRuling>? t_collectedRulings;

    private Tuple<List<PdfLogicalTableCellStyleAnalysis.FillRectangle>, List<PdfLogicalTableLayout.Rule>>? _collectedTablePaint;

    /// <summary>
    /// The cell fills and rules a complete ruling pass saw, or null when no such pass ran. That pass visits the same
    /// primitives as <see cref="VisitIdentityVisualPrimitives"/>.
    /// </summary>
    internal (List<PdfLogicalTableCellStyleAnalysis.FillRectangle> Fills, List<PdfLogicalTableLayout.Rule> Rules)? GetCollectedTablePaint() =>
        Volatile.Read(ref _collectedTablePaint) is { } paint ? (paint.Item1, paint.Item2) : null;

    /// <summary>Lets go of what the ruling pass left for the cell styles of the same read. A later read collects it again.</summary>
    internal void ReleaseCollectedTablePaint() => Volatile.Write(ref _collectedTablePaint, null);

    private IReadOnlyList<PdfTableRuling> CollectTableRulings(PdfUnderstandingPageContext context, bool collectLattice,
        out bool canRefineExistingGeometry, out IReadOnlyList<PdfTableRuling> latticeRulings) {
        canRefineExistingGeometry = false;
        latticeRulings = Array.Empty<PdfTableRuling>();
        context.ThrowIfCancellationRequested();
        bool strict = context.ImagePlacements.Count == 0;
        if (!strict && !collectLattice) return Array.Empty<PdfTableRuling>();
        var (pageBox, rotation, userUnit) = GetVisualMapping();
        (double width, double height) = PdfVisualCoordinateMapper.GetVisualSize(pageBox, rotation, userUnit);
        Matrix2D transform = PdfVisualCoordinateMapper.CreateTransform(pageBox, rotation, userUnit);
        Matrix2D? inverseTransform = null;
        PdfDictionary? resources = ResolveDictionary(GetInheritedValue("Resources"));
        // The text pass already validated the complete sequence under the same decode limits.
        // A memo published by a recovering or color-space-only pass cannot replace that validation.
        if (!collectLattice && HasCachedStrictRulingRejection()) {
            context.ThrowIfCancellationRequested();
            return Array.Empty<PdfTableRuling>();
        }
        var pageContentBudget = new PageContentBudget(this, context.CancellationToken);
        PdfContentSource content = GetContentStreamSequence(pageContentBudget).Source;
        if (content.Length == 0) return Array.Empty<PdfTableRuling>();
        // The paint operators alone settle most pages of text.
        PdfPageInvokedResourceNames? paintOnly = Volatile.Read(ref _rootPaintOperators);
        PdfPageInvokedResourceNames invoked = paintOnly ?? GetRootInvokedResourceNames(content, resources, () => context.ConsumeWork());
        // Borders drawn inside a form object reach the lattice pass only; the strict profile reads root strokes.
        // Otherwise a table needs the sides of two by two cells, or two lines, in the page's own content: a scan, or a
        // page that paints only a background box, has too few to read.
        bool forms = collectLattice && invoked.HasObjectPaint && HasFormXObjects(resources);
        if (collectLattice && !forms && !invoked.CanDrawGrid) {
            context.DrawsNoGrid = true;
            collectLattice = invoked.CanDrawFrame;
            if (!collectLattice && !strict) return Array.Empty<PdfTableRuling>();
        }
        if (!collectLattice && !CanRecoverStrictRulings(invoked)) return Array.Empty<PdfTableRuling>();
        if (!invoked.HasVectorPaint && !forms) return Array.Empty<PdfTableRuling>();
        if (paintOnly is not null) {
            // Without objects the pass can stop as soon as it has seen each color space the content names.
            invoked = invoked.HasObjectPaint
                ? GetRootInvokedResourceNames(content, resources, () => context.ConsumeWork())
                : invoked.WithColorSpaces(GetRootVisibleColorSpaceNames(content, resources, () => context.ConsumeWork()));
        }
        if (invoked.HasObjectPaint) {
            strict = false;
            // Without form objects the only invoked paint is images, which reach the lattice as placements.
            if (!forms) invoked = invoked.WithoutObjectPaint();
        }
        // Primitives arrive with their own colours, so a soft mask or blend mode leaves a border's visibility
        // unknown: both profiles decline the page. The bounded strict profile also declines graphics state it
        // does not model (IsDefault alone does not exclude it); the lattice still reads borders there. Pages the
        // strict profile has already declined are judged from their graphics-state resources, without another
        // pass over the content.
        // Every effect on the timeline starts from the default and changes only through these resources, so when
        // none of them can set a soft mask, a blend mode or unsupported state the timeline cannot decline the page.
        if (strict && AnyGraphicsStateDeclinesStrictRulings(GetGraphicsStateResources(resources, pageContentBudget))) {
            foreach (PdfPageDrawingEffectTransition transition in GetGraphicsEffectTransitions(content, transform, height, pageContentBudget)) {
                context.ConsumeWork();
                PdfPageDrawingEffect effect = transition.Effect;
                if (effect.SoftMask != null || effect.HasUnresolvedSoftMask || effect.BlendMode != OfficeBlendMode.Normal) return Array.Empty<PdfTableRuling>();
                if (effect.HasUnsupportedGraphicsState) {
                    if (!collectLattice) return Array.Empty<PdfTableRuling>();
                    strict = false;
                    break;
                }
            }
        }
        if (!strict && HasMaskingGraphicsState(resources, forms ? new HashSet<PdfStream>() : null, 0, context)) return Array.Empty<PdfTableRuling>();
        if (collectLattice) context.RestartBorderBudget();
        LatticeRulingCollector? lattice = collectLattice ? new LatticeRulingCollector(width, height, ToReadingPoint) : null;
        // Collected in a per-thread list and copied out once, so only the kept rulings are allocated.
        List<PdfTableRuling> rulings = t_collectedRulings ??= new List<PdfTableRuling>();
        rulings.Clear();
        bool uncertain = !strict;
        bool firstPaint = true;
        PaintedRowRulings? paintedRows = null;
        double pageArea = Math.Max(1D, width * height);
        var fills = new List<PdfLogicalTableCellStyleAnalysis.FillRectangle>();
        var cellRules = new List<PdfLogicalTableLayout.Rule>();
        (OfficeColor Color, double Width, double Opacity)? strokePaint = null;
        OfficeColor? rulePaint = null;
        {
            CollectVisualPrimitivesAndForms(content, resources, transform, width, height, Visit,
                new HashSet<PdfStream>(), retainPrimitiveData: false,
                // Letters are not borders, whatever kind of font draws them.
                skipType3Text: true,
                textOutputBudget: CreateTextOutputBudget(), pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root,
                invokedResourceNames: invoked,
                scaleStrokeWidthWithTransform: true);
        }
        Volatile.Write(ref _collectedTablePaint, Tuple.Create(fills, cellRules));
        if (lattice is not null) latticeRulings = lattice.Build(context);
        if (uncertain) return paintedRows?.Build(context, ToReadingPoint) ?? Array.Empty<PdfTableRuling>();
        canRefineExistingGeometry = true;
        PdfTableRuling[] collected = rulings.Count == 0 ? Array.Empty<PdfTableRuling>() : rulings.ToArray();
        rulings.Clear();
        return collected;

        void Visit(PdfPageVisualPrimitive primitive) {
            context.ConsumeWork();
            if (PdfLogicalTableCellStyleAnalysis.TryCreateFill(primitive, pageArea, out var fill)) fills.Add(fill);
            PdfLogicalTableLayout.AddRules(primitive, cellRules);
            lattice?.Add(primitive, context);
            if (firstPaint) {
                firstPaint = false;
                if (strict) paintedRows = PaintedRowRulings.Start(primitive, width, height);
            } else {
                paintedRows?.Add(primitive, width, height, context);
            }
            if (uncertain) return;
            if (primitive.ContentOrderKey?.Depth != 1) { uncertain = true; return; }
            if (primitive.HasFillPaint) {
                if (!TryAddFilledRule(primitive)) uncertain = true;
                return;
            }
            if (!primitive.HasStrokePaint) return;
            double opacity = primitive.StrokeOpacity ?? 1D;
            if (IsFinite(opacity) && opacity <= 0D) return;
            if (!primitive.StrokeColor.HasValue ||
                !IsFinite(primitive.StrokeWidth) || primitive.StrokeWidth <= 0D ||
                !IsFinite(opacity) ||
                primitive.StrokeGradient != null || primitive.StrokeRadialGradient != null || primitive.StrokeTilingPattern != null ||
                primitive.StrokeDashStyle != OfficeStrokeDashStyle.Solid || primitive.StrokeDashPattern is { Array.Count: > 0 }) {
                uncertain = true;
                return;
            }
            OfficeColor color = primitive.StrokeColor.Value;
            if (color.A == 0) return;
            // This root stroke-only profile has no painted background. White strokes
            // on the default white page do not establish visible cell boundaries.
            if (color.R == byte.MaxValue && color.G == byte.MaxValue && color.B == byte.MaxValue) { uncertain = true; return; }
            var paint = (color, primitive.StrokeWidth, opacity);
            // Geometry alone cannot establish that an earlier rule survived later
            // paint. Decline mixed stroke paint before clipping/deduplication: even
            // a partial, clipped or full-span white stroke can erase a black rule.
            if (strokePaint.HasValue && !strokePaint.Value.Equals(paint)) { uncertain = true; return; }
            if (rulePaint.HasValue && !rulePaint.Value.Equals(color)) { uncertain = true; return; }
            strokePaint = paint;
            double pad = primitive.StrokeWidth / 2D;
            if (!Contained(primitive.X - pad, primitive.Y - pad, primitive.X + primitive.Width + pad,
                    primitive.Y + primitive.Height + pad, 0D, 0D, width, height)) return;
            if (primitive.ClipPath is PdfPageClipPath clip &&
                (!clip.IsExact || !clip.IsRectangle || clip.ContainsTextClipping ||
                 !Contained(primitive.X - pad, primitive.Y - pad, primitive.X + primitive.Width + pad,
                    primitive.Y + primitive.Height + pad, clip.X, clip.Y, clip.X + clip.Width, clip.Y + clip.Height))) return;

            if (primitive.Kind == PdfPageVisualPrimitiveKind.Line) Add(primitive.X1, primitive.Y1, primitive.X2, primitive.Y2);
            else if (primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle) {
                double right = primitive.X + primitive.Width, bottom = primitive.Y + primitive.Height;
                Add(primitive.X, primitive.Y, right, primitive.Y);
                Add(right, primitive.Y, right, bottom);
                Add(right, bottom, primitive.X, bottom);
                Add(primitive.X, bottom, primitive.X, primitive.Y);
            } else {
                // Paths may contain many independent straight subpaths. Never retain
                // the parser's borrowed command buffer beyond this visitor.
                OfficePoint? previous = null, start = null;
                foreach (OfficePathCommand command in primitive.PathCommands) {
                    context.ConsumeWork();
                    if (command.Kind == OfficePathCommandKind.MoveTo) previous = start = command.Point;
                    else if (command.Kind == OfficePathCommandKind.LineTo && previous.HasValue) {
                        Add(previous.Value.X, previous.Value.Y, command.Point.X, command.Point.Y);
                        previous = command.Point;
                    } else if (command.Kind == OfficePathCommandKind.Close && previous.HasValue && start.HasValue) {
                        Add(previous.Value.X, previous.Value.Y, start.Value.X, start.Value.Y);
                        previous = start;
                    } else { uncertain = true; return; }
                }
            }
        }

        // Word and other producers draw cell borders as thin filled rectangles rather than strokes. A solid,
        // opaque, non-white rectangle no thicker than 1.5 pt is read as a rule along its long side; the corner
        // squares where rules meet add nothing. Every rule fill must share one colour, as strokes must.
        bool TryAddFilledRule(PdfPageVisualPrimitive primitive) {
            if (primitive.Kind != PdfPageVisualPrimitiveKind.Rectangle || primitive.HasStrokePaint ||
                !primitive.FillColor.HasValue || primitive.FillGradient != null || primitive.FillRadialGradient != null ||
                primitive.FillTilingPattern != null || primitive.IsSelfColoredShading) return false;
            double opacity = primitive.FillOpacity ?? 1D;
            OfficeColor color = primitive.FillColor.Value;
            if (!IsFinite(opacity) || opacity < 1D || color.A < byte.MaxValue) return false;
            if (color.R == byte.MaxValue && color.G == byte.MaxValue && color.B == byte.MaxValue) return false;
            double w = Math.Abs(primitive.Width), h = Math.Abs(primitive.Height);
            double thickness = Math.Min(w, h);
            if (!IsFinite(w) || !IsFinite(h) || thickness <= 0D || thickness > 1.5D) return false;
            if (rulePaint.HasValue && !rulePaint.Value.Equals(color)) return false;
            if (strokePaint.HasValue && !strokePaint.Value.Color.Equals(color)) return false;
            rulePaint = color;
            if (!Contained(primitive.X, primitive.Y, primitive.X + w, primitive.Y + h, 0D, 0D, width, height)) return true;
            if (primitive.ClipPath is PdfPageClipPath clip &&
                (!clip.IsExact || !clip.IsRectangle || clip.ContainsTextClipping ||
                 !Contained(primitive.X, primitive.Y, primitive.X + w, primitive.Y + h, clip.X, clip.Y, clip.X + clip.Width, clip.Y + clip.Height))) return true;
            double left = Math.Min(primitive.X, primitive.X + primitive.Width);
            double top = Math.Min(primitive.Y, primitive.Y + primitive.Height);
            // Producers leave the joint square out of the segments on either side of it; extending each rule by
            // its thickness reconnects them.
            if (w > h * 2D) Add(left - h, top + h / 2D, left + w + h, top + h / 2D);
            else if (h > w * 2D) Add(left + w / 2D, top - w, left + w / 2D, top + h + w);
            return true;
        }

        void Add(double x1, double y1, double x2, double y2) {
            context.ConsumeWork();
            if (uncertain || !IsFinite(x1) || !IsFinite(y1) || !IsFinite(x2) || !IsFinite(y2)) return;
            (double X, double Y) first = ToReadingPoint(x1, y1), second = ToReadingPoint(x2, y2);
            if (!IsFinite(first.X) || !IsFinite(first.Y) || !IsFinite(second.X) || !IsFinite(second.Y)) return;
            double dx = Math.Abs(first.X - second.X), dy = Math.Abs(first.Y - second.Y);
            // Nonorthogonal decorative strokes cannot erase an earlier rule with the
            // same ordinary paint; differing paint has already declined this page.
            if ((dx > TableDetector.RulingTolerance && dy > TableDetector.RulingTolerance) ||
                (dx <= TableDetector.RulingTolerance && dy <= TableDetector.RulingTolerance)) return;
            if (rulings.Count >= TableDetector.MaximumRulingSegments) { uncertain = true; return; }
            rulings.Add(new PdfTableRuling(first.X, first.Y, second.X, second.Y));
        }

        (double X, double Y) ToReadingPoint(double x, double y) {
            // Both collectors use the same page mapping for every endpoint. Resolve its inverse only if
            // a ruling actually needs to be projected.
            Matrix2D inverse = inverseTransform ??= PdfVisualCoordinateMapper.InvertVisualTransform(transform);
            (double X, double Y) user = inverse.Transform(x, height - y);
            return context.ReadingFrame is null ? user : context.ReadingFrame.ToFrame(user.X, user.Y);
        }
    }

    /// <summary>Whether any graphics state the page declares sets a soft mask or a blend mode other than normal.</summary>
    // Masking state anywhere a border can come from: the page's own resources and, when its form objects reach
    // the lattice, theirs (a form's soft mask hides its strokes as surely as the page's does).
    private static bool AnyGraphicsStateDeclinesStrictRulings(Dictionary<string, PdfPageGraphicsStateResource> graphicsStates) {
        foreach (PdfPageGraphicsStateResource state in graphicsStates.Values) {
            if (state.SoftMaskEnabled == true || state.BlendMode is { } blend && blend != OfficeBlendMode.Normal ||
                state.HasUnsupportedEntries || state.HasUnsupportedBlendMode || state.HasUnsupportedSoftMask) return true;
        }
        return false;
    }

    private bool HasMaskingGraphicsState(PdfDictionary? resources, HashSet<PdfStream>? forms, int depth, PdfUnderstandingPageContext context) {
        if (resources is null) return false;
        if (resources.Items.TryGetValue("ExtGState", out PdfObject? value) && ResolveDictionary(value) is PdfDictionary states) {
            foreach (PdfObject item in states.Items.Values) {
                context.ConsumeWork();
                if (ResolveDictionary(item) is not PdfDictionary state) continue;
                if (state.Items.TryGetValue("SMask", out PdfObject? mask) && ResolveObject(mask) is not PdfName { Name: "None" }) return true;
                if (state.Items.TryGetValue("BM", out PdfObject? blend)) {
                    PdfObject? mode = ResolveObject(blend);
                    if (mode is PdfArray modes && modes.Items.Count > 0) mode = ResolveObject(modes.Items[0]);
                    if (mode is not PdfName { Name: "Normal" or "Compatible" }) return true;
                }
            }
        }
        if (forms is null || !resources.Items.TryGetValue("XObject", out PdfObject? objects) ||
            ResolveDictionary(objects) is not PdfDictionary xobjects) return false;
        foreach (PdfObject item in xobjects.Items.Values) {
            context.ConsumeWork();
            if (ResolveObject(item) is not PdfStream stream || !forms.Add(stream) ||
                stream.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtype) && subtype is PdfName { Name: "Image" }) continue;
            // Deeper nesting than a reader can confirm leaves the borders' visibility unknown.
            if (depth >= MaximumMaskingFormDepth) return true;
            if (stream.Dictionary.Items.TryGetValue("Resources", out PdfObject? own) &&
                HasMaskingGraphicsState(ResolveDictionary(own), forms, depth + 1, context)) return true;
        }
        return false;
    }

    private const int MaximumMaskingFormDepth = 8;

    // An image paints every pixel of its box only without a soft mask, stencil, colour-key or explicit mask.
    // An image whose dictionary cannot be found is not assumed to.
    private bool PaintsEveryPixel(PdfImagePlacement image) {
        if (image.HasSoftMask || image.EffectiveBlendMode != OfficeBlendMode.Normal) return false;
        PdfDictionary? dictionary = image.InlineImageStream?.Dictionary;
        if (dictionary is null && image.EffectiveResources is { } resources &&
            resources.Items.TryGetValue("XObject", out PdfObject? value) && ResolveDictionary(value) is PdfDictionary xobjects &&
            xobjects.Items.TryGetValue(image.ResourceName, out PdfObject? entry) && ResolveObject(entry) is PdfStream stream) {
            dictionary = stream.Dictionary;
        }
        if (dictionary is null) return false;
        if (dictionary.Items.TryGetValue("ImageMask", out PdfObject? stencil) && ResolveObject(stencil) is PdfBoolean { Value: true }) return false;
        if (dictionary.Items.TryGetValue("IM", out PdfObject? inlineStencil) && ResolveObject(inlineStencil) is PdfBoolean { Value: true }) return false;
        if (dictionary.Items.ContainsKey("Mask") || dictionary.Items.ContainsKey("SMask")) return false;
        return !dictionary.Items.TryGetValue("SMaskInData", out PdfObject? inData) || ResolveObject(inData) is not PdfNumber { Value: > 0 };
    }

    private bool HasFormXObjects(PdfDictionary? resources) {
        if (resources is null || !resources.Items.TryGetValue("XObject", out PdfObject? value) ||
            ResolveDictionary(value) is not PdfDictionary xobjects) return false;
        foreach (PdfObject item in xobjects.Items.Values) {
            // An entry that is not a plain image stream may hold vector paint.
            if (ResolveObject(item) is not PdfStream stream ||
                !(stream.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtype) && subtype is PdfName { Name: "Image" })) return true;
        }
        return false;
    }

    private static bool Contained(double left, double top, double right, double bottom,
        double outerLeft, double outerTop, double outerRight, double outerBottom) =>
        IsFinite(left) && IsFinite(top) && IsFinite(right) && IsFinite(bottom) &&
        IsFinite(outerLeft) && IsFinite(outerTop) && IsFinite(outerRight) && IsFinite(outerBottom) &&
        left >= outerLeft && top >= outerTop && right <= outerRight && bottom <= outerBottom;
}
