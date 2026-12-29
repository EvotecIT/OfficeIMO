namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    // An image keeps its sharpness when its page shows it larger than it is, so filters work on a finer grid than its own pixels.
    private const double FilterGridPixels = 512D;
    private const double MaximumFilterGridScale = 16D;

    private sealed class SvgFilterResult {
        internal SvgFilterResult(float[] pixels, bool linear, SvgInteractiveBounds region) {
            Pixels = pixels;
            Linear = linear;
            Region = region;
        }
        internal float[] Pixels { get; }
        internal bool Linear { get; }
        internal SvgInteractiveBounds Region { get; }
    }

    /// <summary>
    /// The pixel grid of one filter: the coordinates of the element times a scale along its own axes, so a turned element is
    /// filtered upright and the result is turned with it.
    /// </summary>
    private sealed class SvgFilterGrid {
        internal int Width, Height;
        /// <summary>Grid pixels per scene unit, and per unit of the element along each axis.</summary>
        internal double Scale, ScaleX, ScaleY;
        /// <summary>Grid pixels per pixel of the picture.</summary>
        internal double PictureScale = 1D;
        internal double Left, Top, ViewWidth, ViewHeight;
        /// <summary>The filter region in grid pixels.</summary>
        internal SvgInteractiveBounds Region;
        internal OfficeTransform Transform;
        internal bool Upright;

        internal SvgInteractiveBounds FromLocal(double x, double y, double width, double height) => new SvgInteractiveBounds(
            x * ScaleX - Left, y * ScaleY - Top, (x + width) * ScaleX - Left, (y + height) * ScaleY - Top);
    }

    private static bool TryApplySvgFilterGraph(OfficeDrawing source, SvgFilterGraph graph,
        SvgElementReferenceRegistry references, OfficeTransform transform, out OfficeDrawing result) {
        result = source;
        graph = graph.ForSource(source);
        bool visible = transform.TryInvert(out OfficeTransform inverse);
        bool hasGeometry = TryGetSvgFilterGeometryBounds(source.Elements, out SvgInteractiveBounds sceneBounds);
        if (!visible || graph.Nodes.Count == 0 ||
            !TryResolveFilterRegion(graph, source, inverse, hasGeometry, out SvgInteractiveBounds box, out SvgInteractiveBounds region) ||
            region.Right <= region.Left || region.Bottom <= region.Top) {
            // A filter without a region, and one without steps, shows nothing.
            result = hasGeometry ? CreateEmptySvgFilterResult(source, sceneBounds) : new OfficeDrawing(source.Width, source.Height);
            AddFilteredSemantics(source, OfficeTransform.Identity, result);
            return true;
        }

        SvgFilterGrid? grid = PlanFilterGrid(source, graph, references, transform, inverse, box, region);
        if (grid == null) return false;
        System.Threading.CancellationToken token = references.CancellationToken;
        token.ThrowIfCancellationRequested();
        try {
            SvgFilterResult output = RunFilterGraph(source, graph, grid, box, token);
            OfficeRasterImage painted = WriteFilterPixels(output.Pixels, grid.Width, grid.Height, output.Linear, token);
            byte[] png = OfficeRasterImageEncoder.Encode(painted, OfficeImageExportFormat.Png, null, 16L * 1024L * 1024L, token);
            double width = grid.Width / grid.Scale, height = grid.Height / grid.Scale;
            var tile = new OfficeDrawing(width, height);
            string? description = graph.SourceOnTop ? null : ReadFilteredDescriptions(source);
            tile.AddImage(png, "image/png", new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, width, height)),
                description == null ? null : new OfficeDrawingImageOptions { AltText = description });
            var filtered = new OfficeDrawing(source.Width, source.Height);
            filtered.Fonts.AddRange(source.Fonts);
            if (grid.Upright) {
                double left = (grid.Left / grid.Scale) + transform.OffsetX, top = (grid.Top / grid.Scale) + transform.OffsetY;
                double clipLeft = left + grid.Region.Left / grid.Scale, clipTop = top + grid.Region.Top / grid.Scale;
                double clipRight = left + grid.Region.Right / grid.Scale, clipBottom = top + grid.Region.Bottom / grid.Scale;
                filtered.AddClippedDrawingForRendering(tile, clipLeft, clipTop,
                    OfficeClipPath.Rectangle(clipRight - clipLeft, clipBottom - clipTop), left - clipLeft, top - clipTop);
                if (hasGeometry) ((OfficeDrawingGroup)filtered.Elements[0]).UnfilteredGeometryBounds =
                    (sceneBounds.Left - clipLeft, sceneBounds.Top - clipTop, sceneBounds.Right - clipLeft, sceneBounds.Bottom - clipTop);
            } else {
                OfficeTransform placement = OfficeTransform.Scale(grid.Scale / grid.ScaleX, grid.Scale / grid.ScaleY)
                    .Then(OfficeTransform.Translate(grid.Left / grid.ScaleX, grid.Top / grid.ScaleY)).Then(transform);
                // The grid is larger than the region where a blur or an offset needs the paint around it.
                double clipLeft = Math.Max(0D, grid.Region.Left / grid.Scale), clipTop = Math.Max(0D, grid.Region.Top / grid.Scale);
                double clipWidth = Math.Min(width, grid.Region.Right / grid.Scale) - clipLeft, clipHeight = Math.Min(height, grid.Region.Bottom / grid.Scale) - clipTop;
                var clipped = new OfficeDrawing(width, height);
                if (clipWidth > 0D && clipHeight > 0D) {
                    clipped.AddClippedDrawingForRendering(tile, clipLeft, clipTop, OfficeClipPath.Rectangle(clipWidth, clipHeight), -clipLeft, -clipTop);
                }
                filtered.AddEffectDrawing(clipped, placement);
                if (hasGeometry) ((OfficeDrawingEffectGroup)filtered.Elements[0]).UnfilteredGeometryBounds = (
                    (box.Left * grid.ScaleX - grid.Left) / grid.Scale, (box.Top * grid.ScaleY - grid.Top) / grid.Scale,
                    (box.Right * grid.ScaleX - grid.Left) / grid.Scale, (box.Bottom * grid.ScaleY - grid.Top) / grid.Scale);
            }
            if (graph.SourceOnTop) {
                if (graph.Unbounded) filtered.AddDrawingForClippedRendering(source, 0D, 0D, null);
                else filtered.AddDrawingForClippedRendering(ClipMaskToRegion(source, region.Left, region.Top,
                    region.Right - region.Left, region.Bottom - region.Top, transform), 0D, 0D, null);
            } else {
                // A picture must not take the text and the links of the element away.
                AddFilteredSemantics(source, OfficeTransform.Identity, filtered);
            }
            result = filtered;
            return true;
        } catch (Exception exception) when (exception is InvalidOperationException or OfficeLimitExceededException { Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch }) {
            // Existing managed renderer/encoder limits or unsupported source paint.
            // The importer reports the unapplied filter and retains its source drawing.
            return false;
        } catch (NotSupportedException) {
            // Recognized image formats may require an optional codec. Graph import
            // has no caller codec: retain the original image and report the filter.
            return false;
        }
    }

    /// <summary>Chooses the finest grid that fits the budgets of the document and charges its work.</summary>
    private static SvgFilterGrid? PlanFilterGrid(OfficeDrawing source, SvgFilterGraph graph, SvgElementReferenceRegistry references,
        OfficeTransform transform, OfficeTransform inverse, SvgInteractiveBounds box, SvgInteractiveBounds region) {
        double unitX = Math.Sqrt(transform.M11 * transform.M11 + transform.M12 * transform.M12);
        double unitY = Math.Sqrt(transform.M21 * transform.M21 + transform.M22 * transform.M22);
        bool upright = transform.M11 > 0D && transform.M22 > 0D && Math.Abs(transform.M12) <= 0.000001D && Math.Abs(transform.M21) <= 0.000001D;
        // These effects are defined on the pixels of the picture, so a finer grid would change them.
        bool pixelEffect = graph.Nodes.Any(node => node.Operation is SvgFilterOperation.Convolve or SvgFilterOperation.Lighting);
        double shown = references.PixelScale, size = Math.Max(source.Width, source.Height) * shown;
        double refinement = pixelEffect ? 1D : Math.Min(MaximumFilterGridScale, Math.Max(2D, Math.Ceiling(FilterGridPixels / Math.Max(1D, size))));
        SvgFilterPlan plan = graph.Plan();
        bool cropped = false;
        while (true) {
            SvgInteractiveBounds area = MeasureFilterArea(source, graph, inverse, box, region);
            var grid = new SvgFilterGrid { Scale = shown * refinement, Transform = transform, PictureScale = refinement, Upright = upright, ViewWidth = source.Width, ViewHeight = source.Height };
            grid.ScaleX = unitX * grid.Scale;
            grid.ScaleY = unitY * grid.Scale;
            // Pixels of an upright grid coincide with those of the picture.
            double phaseX = upright ? transform.OffsetX * grid.Scale : 0D, phaseY = upright ? transform.OffsetY * grid.Scale : 0D;
            double left = region.Left * grid.ScaleX, top = region.Top * grid.ScaleY;
            double right = region.Right * grid.ScaleX, bottom = region.Bottom * grid.ScaleY;
            grid.Left = Math.Floor(area.Left * grid.ScaleX + phaseX) - phaseX;
            grid.Top = Math.Floor(area.Top * grid.ScaleY + phaseY) - phaseY;
            double width = Math.Ceiling(area.Right * grid.ScaleX - grid.Left), height = Math.Ceiling(area.Bottom * grid.ScaleY - grid.Top);
            grid.Region = new SvgInteractiveBounds(left - grid.Left, top - grid.Top, right - grid.Left, bottom - grid.Top);
            double pixels = width * height;
            if (width > 0D && height > 0D && width <= int.MaxValue && height <= int.MaxValue && pixels <= SvgElementReferenceRegistry.MaximumIntermediateSurfacePixels) {
                grid.Width = (int)width;
                grid.Height = (int)height;
                double work = pixels * 4D + EstimateSvgFilterSourceWork(source, pixels, references.CancellationToken);
                foreach (SvgFilterNode node in graph.Nodes.Where((_, index) => plan.LastUse[index] >= 0)) {
                    work += pixels * EstimateFilterNodeWork(node, graph, grid, box);
                    // Every step with a picture draws it again.
                    if (node.Content != null) work += EstimateSvgFilterSourceWork(node.Content, pixels, references.CancellationToken);
                    if (node.Image != null) work += EstimateSvgFilterSourceWork(node.Image, pixels, references.CancellationToken);
                }
                // RGBA float results cost four ordinary surfaces each. Include source/alpha,
                // separable temporary, final RGBA, encoder and retained PNG copies before allocating.
                int surfaces = plan.LiveResults * 4 + 24;
                if (references.TryChargeFilterGraph(pixels, surfaces, retainedSurfaces: 3, work, refined: refinement > 1D)) return grid;
            }
            if (refinement > 1D) {
                refinement = Math.Max(1D, refinement / 2D);
            } else if (!cropped && references.EnclosingFilters == 0 && TryCropFilterRegion(source, graph, inverse, box, ref region)) {
                cropped = true;
            } else {
                return null;
            }
        }
    }

    /// <summary>The region and the paint next to it that a blur or an offset carries inside.</summary>
    private static SvgInteractiveBounds MeasureFilterArea(OfficeDrawing source, SvgFilterGraph graph, OfficeTransform inverse, SvgInteractiveBounds box, SvgInteractiveBounds region) {
        if (graph.Unbounded || !graph.Nodes.Any(node => node.Inputs.Any(input => input < 0)) || !TryMeasureFilterPaint(source, inverse, out SvgInteractiveBounds painted)) return region;
        (double reachX, double reachY) = MeasureFilterReach(graph, box);
        return new SvgInteractiveBounds(
            Math.Min(region.Left, Math.Max(painted.Left, region.Left - reachX)), Math.Min(region.Top, Math.Max(painted.Top, region.Top - reachY)),
            Math.Max(region.Right, Math.Min(painted.Right, region.Right + reachX)), Math.Max(region.Bottom, Math.Min(painted.Bottom, region.Bottom + reachY)));
    }

    /// <summary>The painted box of the source including its strokes, in the coordinates of the element.</summary>
    private static bool TryMeasureFilterPaint(OfficeDrawing source, OfficeTransform inverse, out SvgInteractiveBounds painted) {
        if (!TryGetSvgDrawingBounds(source.Elements, out painted)) return false;
        double line = WidestSvgStroke(source);
        painted = new SvgInteractiveBounds(painted.Left - line, painted.Top - line, painted.Right + line, painted.Bottom + line).Transform(inverse);
        return true;
    }

    /// <summary>Limits a region that is too large to the visible part and what can move into it.</summary>
    private static bool TryCropFilterRegion(OfficeDrawing source, SvgFilterGraph graph, OfficeTransform inverse, SvgInteractiveBounds box, ref SvgInteractiveBounds region) {
        if (graph.Nodes.Any(node => node.Operation is SvgFilterOperation.Tile or SvgFilterOperation.Image
                or SvgFilterOperation.Turbulence)) return false;
        (double reachX, double reachY) = MeasureFilterReach(graph, box);
        SvgInteractiveBounds seen = new SvgInteractiveBounds(0D, 0D, source.Width, source.Height).Transform(inverse);
        var cropped = new SvgInteractiveBounds(Math.Max(region.Left, seen.Left - reachX), Math.Max(region.Top, seen.Top - reachY),
            Math.Min(region.Right, seen.Right + reachX), Math.Min(region.Bottom, seen.Bottom + reachY));
        if (cropped.Right <= cropped.Left || cropped.Bottom <= cropped.Top) return false;
        bool smaller = cropped.Right - cropped.Left < region.Right - region.Left || cropped.Bottom - cropped.Top < region.Bottom - region.Top;
        region = cropped;
        return smaller;
    }

    /// <summary>The largest distance over which the steps can carry paint, in units of the element.</summary>
    private static (double X, double Y) MeasureFilterReach(SvgFilterGraph graph, SvgInteractiveBounds box) {
        double unitX = graph.ObjectPrimitives ? box.Right - box.Left : 1D, unitY = graph.ObjectPrimitives ? box.Bottom - box.Top : 1D;
        double x = 0D, y = 0D;
        foreach (SvgFilterNode node in graph.Nodes) {
            double factor = node.Operation switch {
                SvgFilterOperation.Blur => 3D,
                SvgFilterOperation.Offset or SvgFilterOperation.Morphology => 1D,
                _ => 0D
            };
            x += factor * Math.Abs(node.X) * unitX;
            y += factor * Math.Abs(node.Y) * unitY;
            if (node.Operation == SvgFilterOperation.Displacement) {
                x += Math.Abs(node.X) * unitX / 2D;
                y += Math.Abs(node.X) * unitY / 2D;
            } else if (node.Operation == SvgFilterOperation.Convolve) {
                x += node.Values[0];
                y += node.Values[1];
            }
        }
        return (x, y);
    }

    private static double EstimateFilterNodeWork(SvgFilterNode node, SvgFilterGraph graph, SvgFilterGrid grid, SvgInteractiveBounds box) {
        (double x, double y) = ResolveFilterAmounts(node, graph, grid, box);
        return node.Operation switch {
            SvgFilterOperation.Blur => FilterBlurWork(x) + FilterBlurWork(y),
            SvgFilterOperation.Morphology => 2D * (Math.Min(Math.Abs(x), grid.Width) + Math.Min(Math.Abs(y), grid.Height)) + 4D,
            SvgFilterOperation.Convolve => 2D * node.Values[0] * node.Values[1] + 8D,
            SvgFilterOperation.Lighting => 60D,
            SvgFilterOperation.Turbulence => 10D + 40D * Math.Max(0D, node.Values[0]),
            SvgFilterOperation.Matrix or SvgFilterOperation.Transfer => 20D,
            SvgFilterOperation.Merge => 4D + 4D * node.Inputs.Length,
            _ => 8D
        };
    }

    /// <summary>The amounts of a step along the axes of the grid, in its pixels.</summary>
    private static (double X, double Y) ResolveFilterAmounts(SvgFilterNode node, SvgFilterGraph graph, SvgFilterGrid grid, SvgInteractiveBounds box) {
        double x = node.X * grid.ScaleX, y = node.Y * grid.ScaleY;
        return graph.ObjectPrimitives ? (x * (box.Right - box.Left), y * (box.Bottom - box.Top)) : (x, y);
    }

    private static SvgFilterResult RunFilterGraph(OfficeDrawing source, SvgFilterGraph graph, SvgFilterGrid grid, SvgInteractiveBounds box,
        System.Threading.CancellationToken token) {
        int width = grid.Width, height = grid.Height;
        int[] lastUse = graph.Plan().LastUse;
        bool usesSource = graph.Nodes.Where((_, index) => lastUse[index] >= 0).Any(node => node.Inputs.Any(input => input < 0));
        float[] graphic = usesSource
            ? ReadFilterPixels(RenderFilterContent(source, grid, token), linear: false, token)
            : Array.Empty<float>();
        float[]? alpha = null;
        var results = new SvgFilterResult?[graph.Nodes.Count];
        for (int index = 0; index < graph.Nodes.Count; index++) {
            token.ThrowIfCancellationRequested();
            if (lastUse[index] < 0) continue;
            SvgFilterNode node = graph.Nodes[index];
            SvgInteractiveBounds region = ResolveFilterStepRegion(node, graph, grid, box, results);
            float[] output = RunFilterNode(node, graph, grid, box, region, Input, results, token);
            if (!node.Unclipped) ClipFilterPixels(output, width, height, region, token);
            results[index] = new SvgFilterResult(output, node.Linear, region);
            foreach (int input in node.Inputs) if (input >= 0 && lastUse[input] == index && input != index) results[input] = new SvgFilterResult(Array.Empty<float>(), true, results[input]!.Region);

            float[] Input(int input) {
                int resolved = node.Inputs[input];
                if (resolved == FilterSourceAlpha) return alpha ??= TakeFilterAlpha(graphic, width, height, token);
                if (resolved == FilterSource) return ConvertFilterPixels(graphic, false, node.Linear, width, token);
                return ConvertFilterPixels(results[resolved]!.Pixels, results[resolved]!.Linear, node.Linear, width, token);
            }
        }
        return results[results.Length - 1]!;
    }

    private static float[] RunFilterNode(SvgFilterNode node, SvgFilterGraph graph, SvgFilterGrid grid, SvgInteractiveBounds box, SvgInteractiveBounds region,
        Func<int, float[]> input, SvgFilterResult?[] results, System.Threading.CancellationToken token) {
        int width = grid.Width, height = grid.Height;
        (double x, double y) = ResolveFilterAmounts(node, graph, grid, box);
        switch (node.Operation) {
            case SvgFilterOperation.Blur: return BlurFilterPixels(input(0), width, height, x, y, token);
            case SvgFilterOperation.Offset: return OffsetFilterPixels(input(0), width, height, x, y, token);
            case SvgFilterOperation.Matrix: return MatrixFilterPixels(input(0), width, height, node.Values, token);
            case SvgFilterOperation.Transfer: return TransferFilterPixels(input(0), width, height, node.Curves!, token);
            case SvgFilterOperation.Composite: return CompositeFilterPixels(input(0), input(1), width, height, node.Mode, node.Values, token);
            case SvgFilterOperation.Blend: return BlendFilterPixels(input(0), input(1), width, height, node.BlendMode, token);
            case SvgFilterOperation.Flood: return FloodFilterPixels(width, height, node.Color, node.Linear, token);
            case SvgFilterOperation.Morphology: return MorphologyFilterPixels(input(0), width, height, x, y, node.Mode == "dilate", token);
            case SvgFilterOperation.Convolve: return ConvolveKernelPixels(input(0), width, height, node, token);
            case SvgFilterOperation.Displacement:
                double scaleX = node.X * grid.ScaleX * (graph.ObjectPrimitives ? box.Right - box.Left : 1D);
                double scaleY = node.X * grid.ScaleY * (graph.ObjectPrimitives ? box.Bottom - box.Top : 1D);
                return DisplaceFilterPixels(input(0), input(1), width, height, scaleX, scaleY, (int)node.Values[0], (int)node.Values[1], token);
            case SvgFilterOperation.Lighting: return LightFilterPixels(input(0), node, graph, grid, box, region, token);
            case SvgFilterOperation.Turbulence: return TurbulenceFilterPixels(node, graph, grid, region, token);
            case SvgFilterOperation.Tile:
                SvgInteractiveBounds tile = node.Inputs[0] >= 0 ? results[node.Inputs[0]]!.Region : grid.Region;
                return TileFilterPixels(input(0), width, height, tile, token);
            case SvgFilterOperation.Image:
                OfficeDrawing? canvas = PlaceFilterImage(node, graph, grid, region);
                return canvas == null ? new float[checked(width * height * 4)]
                    : ReadFilterPixels(RenderFilterCanvas(canvas, grid, token), node.Linear, token);
            default: {
                var output = new float[checked(width * height * 4)];
                for (int index = 0; index < node.Inputs.Length; index++) PaintFilterPixels(input(index), output, width, height, token);
                return output;
            }
        }
    }

    private static OfficeDrawing? PlaceFilterImage(SvgFilterNode node, SvgFilterGraph graph, SvgFilterGrid grid, SvgInteractiveBounds region) {
        if (node.Content != null) {
            // The origin of the shown element lies at the corner of the step, as in browsers.
            var moved = new OfficeDrawing(grid.Width / grid.Scale, grid.Height / grid.Scale);
            moved.AddDrawingForClippedRendering(PlaceFilterContent(node.Content, grid),
                (region.Left + grid.Left + graph.ViewX * grid.ScaleX) / grid.Scale, (region.Top + grid.Top + graph.ViewY * grid.ScaleY) / grid.Scale, null);
            return moved;
        }
        double width = (region.Right - region.Left) / grid.Scale, height = (region.Bottom - region.Top) / grid.Scale;
        if (node.Image == null || !(width > 0D) || !(height > 0D)) return null;
        var fitted = new OfficeDrawing(width, height);
        fitted.AddEffectDrawing(node.Image, ResolveViewportTransform(node.Image.Width, node.Image.Height, width, height, node.Alignment, node.Slice));
        var canvas = new OfficeDrawing(grid.Width / grid.Scale, grid.Height / grid.Scale);
        canvas.AddClippedDrawingForRendering(fitted, region.Left / grid.Scale, region.Top / grid.Scale, OfficeClipPath.Rectangle(width, height), 0D, 0D);
        return canvas;
    }

    private static OfficeRasterImage RenderFilterContent(OfficeDrawing source, SvgFilterGrid grid, System.Threading.CancellationToken token) =>
        RenderFilterCanvas(PlaceFilterContent(source, grid), grid, token);

    /// <summary>Puts scene content on the grid, including the part outside the viewport: a later step may move it into view.</summary>
    private static OfficeDrawing PlaceFilterContent(OfficeDrawing source, SvgFilterGrid grid) {
        var canvas = new OfficeDrawing(grid.Width / grid.Scale, grid.Height / grid.Scale);
        if (grid.Upright) {
            canvas.AddDrawingForClippedRendering(source, -(grid.Left / grid.Scale + grid.Transform.OffsetX), -(grid.Top / grid.Scale + grid.Transform.OffsetY), null);
            return canvas;
        }
        if (!grid.Transform.TryInvert(out OfficeTransform inverse)) return canvas;
        SvgInteractiveBounds area = new SvgInteractiveBounds(grid.Left / grid.ScaleX, grid.Top / grid.ScaleY,
            (grid.Left + grid.Width) / grid.ScaleX, (grid.Top + grid.Height) / grid.ScaleY).Transform(grid.Transform);
        var turned = new OfficeDrawing(Math.Max(0.001D, area.Right - area.Left), Math.Max(0.001D, area.Bottom - area.Top));
        turned.AddDrawingForClippedRendering(source, -area.Left, -area.Top, null);
        canvas.AddEffectDrawing(turned, OfficeTransform.Translate(area.Left, area.Top).Then(inverse)
            .Then(OfficeTransform.Scale(grid.ScaleX / grid.Scale, grid.ScaleY / grid.Scale))
            .Then(OfficeTransform.Translate(-grid.Left / grid.Scale, -grid.Top / grid.Scale)));
        return canvas;
    }

    private static OfficeRasterImage RenderFilterCanvas(OfficeDrawing canvas, SvgFilterGrid grid, System.Threading.CancellationToken token) {
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(canvas, new OfficeDrawingRasterRenderOptions {
            Scale = grid.Scale,
            MaxRasterPixels = (long)SvgElementReferenceRegistry.MaximumIntermediateSurfacePixels,
            ThrowOnImageDecodeFailure = true,
            LimitRasterPaintWork = true,
            CancellationToken = token
        });
        if (raster.Width == grid.Width && raster.Height == grid.Height) return raster;
        // A size that is not a whole number of pixels after the division can round to a neighbor.
        var exact = new OfficeRasterImage(grid.Width, grid.Height);
        int row = Math.Min(raster.Width, grid.Width) * 4;
        for (int y = 0; y < Math.Min(raster.Height, grid.Height); y++) Buffer.BlockCopy(raster.PixelBuffer, y * raster.Width * 4, exact.PixelBuffer, y * grid.Width * 4, row);
        return exact;
    }

    private static OfficeDrawing CreateEmptySvgFilterResult(OfficeDrawing source, SvgInteractiveBounds bounds) {
        var result = new OfficeDrawing(source.Width, source.Height);
        result.AddClippedDrawingForRendering(new OfficeDrawing(source.Width, source.Height), 0D, 0D, OfficeClipPath.Empty(), 0D, 0D);
        ((OfficeDrawingGroup)result.Elements[0]).UnfilteredGeometryBounds = (bounds.Left, bounds.Top, bounds.Right, bounds.Bottom);
        return result;
    }

    /// <summary>Whether paint can let what is under it show through.</summary>
    internal static bool ContainsTranslucentFilterPaint(OfficeDrawing drawing) => drawing.Elements.Any(element => element switch {
        OfficeDrawingShape { Shape: OfficeShape shape } => shape.FillOpacity is > 0D and < 1D || shape.StrokeOpacity is > 0D and < 1D
            || IsTranslucentPaint(shape.FillColor, shape.FillGradient, shape.FillRadialGradient)
            || IsTranslucentPaint(shape.StrokeColor, shape.StrokeGradient, shape.StrokeRadialGradient),
        OfficeDrawingText text => IsTranslucent(text.Color),
        OfficeDrawingRichText text => text.Runs.Any(run => IsTranslucent(run.Color)),
        OfficeDrawingImage image => image.Opacity is > 0D and < 1D || image.IsSoftMasked || !IsOpaqueFormat(image.EncodedBytes),
        OfficeDrawingGroup group => ContainsTranslucentFilterPaint(group.InnerDrawing),
        OfficeDrawingEffectGroup effect => effect.Opacity is > 0D and < 1D || effect.SoftMask != null || ContainsTranslucentFilterPaint(effect.InnerDrawing),
        OfficeDrawingTilingPattern pattern => ContainsTranslucentFilterPaint(pattern.InnerTile),
        _ => false
    });

    /// <summary>Whether an encoded picture has no place for transparency: a JPEG, or a PNG with only gray or RGB samples.</summary>
    private static bool IsOpaqueFormat(byte[] bytes) =>
        bytes.Length > 2 && bytes[0] == 0xFF && bytes[1] == 0xD8 ||
        bytes.Length > 25 && bytes[0] == 0x89 && bytes[1] == (byte)'P' && bytes[25] is 0 or 2 && !HasPngTransparency(bytes);

    private static bool HasPngTransparency(byte[] bytes) {
        // The chunk that names a transparent color comes before the samples.
        for (long offset = 8L; offset + 8L <= bytes.Length;) {
            int at = (int)offset;
            uint length = (uint)(bytes[at] << 24 | bytes[at + 1] << 16 | bytes[at + 2] << 8 | bytes[at + 3]);
            string type = System.Text.Encoding.ASCII.GetString(bytes, at + 4, 4);
            if (type == "tRNS") return true;
            if (type == "IDAT") return false;
            offset += length + 12L;
        }
        return false;
    }

    /// <summary>Whether a fill or a stroke is translucent. A gradient paints in place of the color.</summary>
    private static bool IsTranslucentPaint(OfficeColor? color, OfficeLinearGradient? linear, OfficeRadialGradient? radial) =>
        (linear?.Stops ?? radial?.Stops) is { } stops ? stops.Any(stop => stop.Color.A < 255) : IsTranslucent(color);

    private static bool IsTranslucent(OfficeColor? color) => color is { A: > 0 and < 255 };

    /// <summary>Resolves the box of the element and the filter region, both in the coordinates of the element.</summary>
    private static bool TryResolveFilterRegion(SvgFilterGraph graph, OfficeDrawing source, OfficeTransform inverse, bool hasGeometry,
        out SvgInteractiveBounds box, out SvgInteractiveBounds region) {
        box = region = default;
        if (hasGeometry) TryGetSvgFilterGeometryBounds(source.Elements, out box, inverse);
        if (graph.Unbounded) {
            if (!TryMeasureFilterPaint(source, inverse, out SvgInteractiveBounds painted)) {
                if (!hasGeometry) return false;
                painted = box;
            }
            if (hasGeometry) painted = painted.Union(box);
            (double reachX, double reachY) = MeasureFilterReach(graph, box);
            region = new SvgInteractiveBounds(painted.Left - reachX, painted.Top - reachY, painted.Right + reachX, painted.Bottom + reachY);
        } else {
            if (!hasGeometry && (!graph.UserRegion || graph.ObjectPrimitives)) return false;
            double bw = box.Right - box.Left, bh = box.Bottom - box.Top;
            SvgInteractiveBounds view = new SvgInteractiveBounds(0D, 0D, source.Width, source.Height);
            double basisX = graph.UserRegion ? view.Right : bw, basisY = graph.UserRegion ? view.Bottom : bh;
            if (!TryFilterRegionLength(graph.X, basisX, graph.UserRegion, out double x, out bool xp) ||
                !TryFilterRegionLength(graph.Y, basisY, graph.UserRegion, out double y, out bool yp) ||
                !TryFilterRegionLength(graph.Width, basisX, graph.UserRegion, out double w, out _) ||
                !TryFilterRegionLength(graph.Height, basisY, graph.UserRegion, out double h, out _)) return false;
            x += graph.UserRegion ? xp ? 0D : -graph.ViewX : box.Left;
            y += graph.UserRegion ? yp ? 0D : -graph.ViewY : box.Top;
            region = new SvgInteractiveBounds(x, y, x + w, y + h);
        }
        return FiniteFilterNumber(region.Left) && FiniteFilterNumber(region.Top) && FiniteFilterNumber(region.Right) && FiniteFilterNumber(region.Bottom);
    }

    /// <summary>The part of the grid a step may paint: its own rectangle, else that of its inputs, else the filter region.</summary>
    private static SvgInteractiveBounds ResolveFilterStepRegion(SvgFilterNode node, SvgFilterGraph graph, SvgFilterGrid grid, SvgInteractiveBounds box, SvgFilterResult?[] results) {
        SvgInteractiveBounds region = grid.Region;
        if (node.Inputs.Length > 0 && node.Operation != SvgFilterOperation.Tile && node.Inputs.All(input => input >= 0)) {
            region = results[node.Inputs[0]]!.Region;
            for (int index = 1; index < node.Inputs.Length; index++) region = region.Union(results[node.Inputs[index]]!.Region);
        }
        if (!node.HasRegion) return region;
        double left = region.Left, top = region.Top, width = region.Right - region.Left, height = region.Bottom - region.Top;
        bool user = !graph.ObjectPrimitives;
        double viewWidth = grid.ViewWidth, viewHeight = grid.ViewHeight;
        double bw = box.Right - box.Left, bh = box.Bottom - box.Top;
        if (node.RegionX != null && TryFilterRegionLength(node.RegionX, user ? viewWidth : bw, user, out double x, out bool xp))
            left = (user ? xp ? x : x - graph.ViewX : box.Left + x) * grid.ScaleX - grid.Left;
        if (node.RegionY != null && TryFilterRegionLength(node.RegionY, user ? viewHeight : bh, user, out double y, out bool yp))
            top = (user ? yp ? y : y - graph.ViewY : box.Top + y) * grid.ScaleY - grid.Top;
        if (node.RegionWidth != null && TryFilterRegionLength(node.RegionWidth, user ? viewWidth : bw, user, out double w, out _)) width = Math.Max(0D, w) * grid.ScaleX;
        if (node.RegionHeight != null && TryFilterRegionLength(node.RegionHeight, user ? viewHeight : bh, user, out double h, out _)) height = Math.Max(0D, h) * grid.ScaleY;
        return new SvgInteractiveBounds(left, top, left + width, top + height);
    }

    private static double WidestSvgStroke(OfficeDrawing drawing) {
        double widest = 0D;
        foreach (OfficeDrawingElement element in drawing.Elements) {
            if (element is OfficeDrawingShape shape) {
                if (shape.Shape.StrokeColor.HasValue) widest = Math.Max(widest, shape.Shape.StrokeWidth);
            } else if (element is OfficeDrawingGroup group) {
                widest = Math.Max(widest, WidestSvgStroke(group.InnerDrawing));
            } else if (element is OfficeDrawingEffectGroup effect) {
                widest = Math.Max(widest, WidestSvgStroke(effect.InnerDrawing));
            }
        }
        return widest;
    }

    private static bool TryFilterRegionLength(string text, double basis, bool userSpace,
        out double length, out bool percentage) {
        if (userSpace || text.Trim().EndsWith("%", StringComparison.Ordinal))
            return TryViewportLength(text, basis, out length, out percentage);
        percentage = false;
        if (!TryParseFiniteNumber(text, 0D, out double fraction)) { length = 0D; return false; }
        length = fraction * basis;
        return FiniteFilterNumber(length);
    }

    private static void ClipFilterPixels(float[] pixels, int width, int height, SvgInteractiveBounds region, System.Threading.CancellationToken token) {
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            double coverageY = Math.Max(0D, Math.Min(y + 1D, region.Bottom) - Math.Max(y, region.Top));
            for (int x = 0; x < width; x++) {
                double coverageX = Math.Max(0D, Math.Min(x + 1D, region.Right) - Math.Max(x, region.Left));
                float coverage = (float)(coverageX * coverageY);
                int offset = (y * width + x) * 4;
                // Filter buffers store premultiplied RGBA. Clip every component so
                // later offsets cannot move fully opaque fractional edge pixels inward.
                if (coverage <= 0.0001F) Array.Clear(pixels, offset, 4);
                else if (coverage < 0.9999F) {
                    for (int channel = 0; channel < 4; channel++) pixels[offset + channel] *= coverage;
                }
            }
        }
    }

    private static float[] TakeFilterAlpha(float[] graphic, int width, int height, System.Threading.CancellationToken token) {
        var alpha = new float[graphic.Length];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int i = y * width * 4 + 3; i < (y + 1) * width * 4; i += 4) alpha[i] = graphic[i];
        }
        return alpha;
    }

    /// <summary>Returns the pixels in the color space of the step that reads them. The input stays unchanged.</summary>
    private static float[] ConvertFilterPixels(float[] pixels, bool linear, bool toLinear, int width, System.Threading.CancellationToken token) {
        if (linear == toLinear) return pixels;
        var output = new float[pixels.Length];
        for (int i = 0; i < pixels.Length; i += 4) {
            if (i % (width * 4) == 0) token.ThrowIfCancellationRequested();
            float alpha = pixels[i + 3];
            output[i + 3] = alpha;
            if (alpha <= 0F) continue;
            for (int c = 0; c < 3; c++) {
                float channel = pixels[i + c];
                if (channel <= 0F) continue;
                output[i + c] = channel >= alpha ? alpha : (float)(toLinear ? FilterSrgbToLinear(channel / alpha) : FilterLinearToSrgb(channel / alpha)) * alpha;
            }
        }
        return output;
    }

    private static float[] ReadFilterPixels(OfficeRasterImage image, bool linear, System.Threading.CancellationToken token) {
        byte[] bytes = image.PixelBuffer;
        var pixels = new float[bytes.Length];
        var levels = new float[256];
        for (int level = 0; level < levels.Length; level++) levels[level] = (float)(linear ? FilterSrgbToLinear(level / 255D) : level / 255D);
        for (int y = 0; y < image.Height; y++) {
            token.ThrowIfCancellationRequested();
            for (int i = y * image.Width * 4; i < (y + 1) * image.Width * 4; i += 4) {
                float alpha = bytes[i + 3] / 255F;
                for (int c = 0; c < 3; c++) pixels[i + c] = levels[bytes[i + c]] * alpha;
                pixels[i + 3] = alpha;
            }
        }
        return pixels;
    }

    private static OfficeRasterImage WriteFilterPixels(float[] pixels, int width, int height, bool linear,
        System.Threading.CancellationToken token) {
        var bytes = new byte[pixels.Length];
        for (int y = 0; y < height; y++) {
            token.ThrowIfCancellationRequested();
            for (int i = y * width * 4; i < (y + 1) * width * 4; i += 4) {
                double alpha = FilterClamp(pixels[i + 3]);
                bytes[i + 3] = FilterByte(alpha);
                if (alpha <= 0D) continue;
                for (int c = 0; c < 3; c++) {
                    double channel = FilterClamp(pixels[i + c] / alpha);
                    bytes[i + c] = FilterByte(linear ? FilterLinearToSrgb(channel) : channel);
                }
            }
        }
        return OfficeRasterImage.FromOwnedRgba32(width, height, bytes);
    }

    private static double FilterClamp(double value) => double.IsNaN(value) ? 0D : Math.Min(1D, Math.Max(0D, value));
    private static byte FilterByte(double value) => (byte)Math.Round(FilterClamp(value) * 255D);
    private static double FilterSrgbToLinear(double value) => value <= 0.04045D ? value / 12.92D : Math.Pow((value + 0.055D) / 1.055D, 2.4D);
    private static double FilterLinearToSrgb(double value) => value <= 0.0031308D ? value * 12.92D : 1.055D * Math.Pow(value, 1D / 2.4D) - 0.055D;
}
