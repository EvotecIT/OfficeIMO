using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// Turns filters and 3D transforms of finished pages into ordinary paint, so every output shows the same result.
    /// Masks and blend modes stay in the scene, because each output has its own way to draw them.
    /// </summary>
    private IReadOnlyList<HtmlRenderPage> ProjectPaintEffects(IReadOnlyList<HtmlRenderPage> pages) => !_projectsEffects ? pages
        : pages.Select(page => page.WithScene(ProjectPaintEffects(page.Scene, null))).ToArray();

    /// <summary>
    /// Finds the space that the effects of finished pages take without drawing them. The pages only serve to
    /// measure layout overflow: their effect bitmaps are empty, and nothing is reported or counted for them.
    /// </summary>
    private IReadOnlyList<HtmlRenderPage> MeasurePaintEffects(IReadOnlyList<HtmlRenderPage> pages) {
        if (!_projectsEffects) return pages;
        double drawn = _effectPixels;
        _measuresEffects = true;
        try {
            return ProjectPaintEffects(pages);
        } finally {
            _measuresEffects = false;
            _effectPixels = drawn;
        }
    }

    private IReadOnlyList<HtmlRenderVisual> ProjectPaintEffects(IReadOnlyList<HtmlRenderVisual> visuals, Space3D? space) {
        var projected = new List<HtmlRenderVisual>(visuals.Count);
        bool changed = false;
        foreach (HtmlRenderVisual visual in visuals.OrderBy(item => item.PaintOrder)) {
            int start = projected.Count;
            if (GetGroupChildren(visual) is not { } children) {
                projected.Add(visual);
                continue;
            }
            CheckCancellation();
            if (visual is HtmlRenderEffectGroup { Effects.ThreeD: not null } plane) {
                projected.AddRange(ProjectPlane(plane, space).OrderBy(item => item.Depth).Select(item => item.Visual));
            } else {
                IReadOnlyList<HtmlRenderVisual> content = ProjectPaintEffects(children, space);
                if (visual is HtmlRenderEffectGroup { Effects.Filters.Count: > 0 } filtered) {
                    projected.AddRange(ApplyFilters(content, filtered.Effects.Filters, filtered));
                } else {
                    projected.Add(ReferenceEquals(content, children) ? visual : CloneGroupWithChildren(visual, content));
                }
            }
            if (projected.Count == start + 1 && ReferenceEquals(projected[start], visual)) continue;
            changed = true;
            for (int index = start; index < projected.Count; index++) projected[index] = visual.CopyStackingContextTo(projected[index].Translate(0D, 0D, 0));
        }
        if (!changed) return visuals;
        for (int index = 0; index < projected.Count; index++) projected[index] = projected[index].Translate(0D, 0D, index);
        return projected;
    }

    private IReadOnlyList<HtmlRenderVisual> ApplyFilters(IReadOnlyList<HtmlRenderVisual> visuals, IReadOnlyList<HtmlCssFilter> filters, HtmlRenderEffectGroup group) {
        string source = group.Source ?? "filter";
        // Functions such as brightness(1) change nothing, and images need not be decoded for them.
        filters = filters.Where(filter => !HtmlCssFilterColors.IsIdentity(filter)).ToArray();
        for (int index = 0; index < filters.Count && visuals.Count > 0; index++) {
            HtmlCssFilter filter = filters[index];
            switch (filter.Kind) {
                case HtmlCssFilterKind.Opacity:
                    if (filter.Amount < 1D) visuals = new[] {
                        new HtmlRenderEffectGroup(group.X, group.Y, group.Width, group.Height, OfficeTransform.Identity, filter.Amount, visuals, 0, source)
                    };
                    break;
                case HtmlCssFilterKind.Blur:
                    if (filter.Amount > 0D) visuals = BlurPaint(visuals, filter.Amount, source);
                    break;
                case HtmlCssFilterKind.DropShadow:
                    visuals = AddDropShadow(visuals, filter.Shadow!, source);
                    break;
                default:
                    Func<OfficeColor, OfficeColor> map = HtmlCssFilterColors.CreateMap(filter);
                    // Consecutive colour functions share one pass over the paint and its images.
                    while (index + 1 < filters.Count && HtmlCssFilterColors.IsColorFunction(filters[index + 1].Kind)) {
                        Func<OfficeColor, OfficeColor> previous = map, next = HtmlCssFilterColors.CreateMap(filters[++index]);
                        map = color => next(previous(color));
                    }
                    visuals = RecolorPaint(visuals, map, source);
                    break;
            }
        }
        return visuals;
    }

    private IReadOnlyList<HtmlRenderVisual> RecolorPaint(IReadOnlyList<HtmlRenderVisual> visuals, Func<OfficeColor, OfficeColor> map, string source) {
        if (_measuresEffects) return visuals;
        if (ContainsColorGlyphs(visuals))
            AddUnsupported(HtmlRenderDiagnosticCodes.CssPropertyUnsupported, "A CSS color filter did not change the color glyphs of a font.", source, "filter");
        var images = new Dictionary<byte[], byte[]?>();
        return new HtmlRenderColorMap(map, bytes => {
            if (!images.TryGetValue(bytes, out byte[]? mapped)) images[bytes] = mapped = MapImagePixels(bytes, map, source);
            return mapped;
        }).Apply(visuals);
    }

    // Emoji and other color glyphs bring their own artwork from the font.
    private bool ContainsColorGlyphs(IReadOnlyList<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual is HtmlRenderText text) {
                if (text.Color.A == 0) continue;
                var checks = _operationBudget.ColorGlyphChecks.GetOrCreateValue(text.Text);
                var key = (text.Font.FamilyName, text.FontDescriptor);
                if (checks.TryGetValue(key, out bool painted)) {
                    if (painted) return true;
                    continue;
                }
                foreach (OfficeFontFallbackRun run in _fonts.PlanFallbackRuns(text.Text, text.Font.FamilyName, text.FontDescriptor)) {
                    if (_fonts.TryResolveFaceForText(run.Text, run.FamilyRequest, out OfficeFontFace? face, text.FontDescriptor)
                        && face?.Program is OfficeTrueTypeFont font && font.ContainsPaintedColorGlyph(run.Text, _cancellationToken)) {
                        checks[key] = true;
                        return true;
                    }
                }
                checks[key] = false;
            } else if (visual is not HtmlRenderEffectGroup { Opacity: <= 0D } && GetGroupChildren(visual) is { } children && ContainsColorGlyphs(children)) return true;
        }
        return false;
    }

    private IReadOnlyList<HtmlRenderVisual> BlurPaint(IReadOnlyList<HtmlRenderVisual> visuals, double deviation, string source) {
        // Past this width nothing recognizable is left, and the blur would cover an unbounded area.
        deviation = Math.Min(deviation, 1000D);
        if (RasterizePaint(visuals, BlurScale(deviation), deviation * 3D) is not { } raster
            || CreateRasterVisual(BlurRaster(raster, deviation), raster.PixelWidth / raster.Scale, raster.PixelHeight / raster.Scale,
                raster.X, raster.Y, CollectAlternativeText(visuals), source) is not { } blurred) {
            ReportUndrawnEffect("A CSS blur exceeded the bitmap limits and was not drawn.", source, "filter=blur");
            return visuals;
        }
        return RasterWithText(blurred, visuals, OfficeTransform.Identity, source);
    }

    private static IReadOnlyList<HtmlRenderVisual> RasterWithText(HtmlRenderImage raster, IReadOnlyList<HtmlRenderVisual> visuals, OfficeTransform transform, string? source) {
        HtmlRenderVisual? text = CreateHiddenText(visuals, transform, source);
        HtmlRenderVisual paint = raster.AltText == null ? AsArtifact(raster, source) : raster;
        return text == null ? new[] { paint } : new[] { paint, text.Translate(0D, 0D, 1) };
    }

    private IReadOnlyList<HtmlRenderVisual> AddDropShadow(IReadOnlyList<HtmlRenderVisual> visuals, OfficeShadow shadow, string source) {
        if (shadow.Opacity <= 0D) return visuals;
        double deviation = Math.Min(shadow.BlurRadius, 1000D);
        double scale = deviation > 0D ? BlurScale(deviation) : EffectRasterScale;
        if (RasterizePaint(visuals, scale, deviation * 3D) is not { } raster) return NotDrawn();
        double width = raster.PixelWidth / raster.Scale, height = raster.PixelHeight / raster.Scale;
        OfficeRasterImage? silhouette = raster.Image == null ? null : OfficeRasterFilters.Map(raster.Image, (color, _, _) =>
            OfficeColor.FromRgba(shadow.Color.R, shadow.Color.G, shadow.Color.B, (byte)Math.Round(color.A * shadow.Opacity)), _cancellationToken);
        if (CreateRasterVisual(BlurRaster(raster with { Image = silhouette }, deviation), width, height,
            raster.X + shadow.OffsetX, raster.Y + shadow.OffsetY, null, source + ":drop-shadow") is not { } image) return NotDrawn();
        return new[] { AsArtifact(image, source + ":drop-shadow") }.Concat(visuals).Select((visual, index) => visual.Translate(0D, 0D, index)).ToArray();

        IReadOnlyList<HtmlRenderVisual> NotDrawn() {
            ReportUndrawnEffect("A CSS drop-shadow exceeded the bitmap limits and was not drawn.", source, "filter=drop-shadow");
            return visuals;
        }
    }
}
