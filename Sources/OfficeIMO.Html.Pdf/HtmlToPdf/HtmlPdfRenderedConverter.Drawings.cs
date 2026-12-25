using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    private static void AddDrawing(
        PdfCore.PdfPageCanvas canvas,
        HtmlRenderDrawing visual,
        RegisteredWebFonts webFonts, PdfImageResourceCache imageResources,
        PdfCore.PdfConversionReport conversionReport,
        CancellationToken cancellationToken,
        bool suppressLink,
        LinkTargets? linkTargets) {
        OfficeDrawing source = visual.Drawing;
        double scaleX = visual.Width / source.Width;
        double scaleY = visual.Height / source.Height;
        if (TryAddRasterizedDrawingEffect(
                canvas,
                visual,
                source,
                Math.Max(scaleX, scaleY),
                imageResources,
                conversionReport,
                cancellationToken,
                suppressLink)) return;
        double originX = visual.X * PointsPerCssPixel;
        double originY = visual.Y * PointsPerCssPixel;
        bool fragmentLink = !suppressLink && IsFragmentLink(visual.LinkUri);
        OfficeTransform drawingToPage = OfficeTransform.Scale(scaleX * PointsPerCssPixel, scaleY * PointsPerCssPixel)
            .Then(OfficeTransform.Translate(originX, originY));
        OfficeTransform pageToDrawing = drawingToPage.Invert();

        void AddElements(PdfCore.PdfPageCanvas target, IReadOnlyList<OfficeDrawingElement> elements) {
            var shapeBatch = new OfficeDrawing(source.Width, source.Height);
            void FlushShapes() {
                if (shapeBatch.Elements.Count == 0) return;
                cancellationToken.ThrowIfCancellationRequested();
                target.DrawingForClippedRendering(
                    shapeBatch,
                    originX,
                    originY,
                    visual.Width * PointsPerCssPixel,
                    visual.Height * PointsPerCssPixel);
                shapeBatch = new OfficeDrawing(source.Width, source.Height);
            }

            foreach (OfficeDrawingElement element in elements) {
                cancellationToken.ThrowIfCancellationRequested();
                if (element is OfficeDrawingShape shape) {
                    // Nested SVG clips, filters, and foreign-object viewports may retain
                    // deliberately out-of-bounds paint that is clipped by an ancestor group.
                    shapeBatch.AddShapeForClippedRendering(shape.Shape, shape.X, shape.Y);
                    continue;
                }
                if (element is OfficeDrawingGroup drawingGroup) {
                    FlushShapes();
                    OfficeTransform groupTransform = OfficeTransform.Translate(drawingGroup.X, drawingGroup.Y);
                    if (drawingGroup.FrameTransform.HasValue && drawingGroup.FrameTransform.Value.HasTransform) {
                        groupTransform = groupTransform.Then(drawingGroup.FrameTransform.Value.CreateDestinationTransform());
                    }
                    OfficeTransform pageGroupTransform = pageToDrawing
                        .Then(groupTransform)
                        .Then(drawingToPage);
                    OfficeDrawing nestedDrawing = drawingGroup.Drawing;
                    Action<PdfCore.PdfPageCanvas> addGroupPaint = groupTarget => groupTarget.Effect(pageGroupTransform, 1D, grouped => {
                        grouped.SourceClip(
                            originX,
                            originY,
                            drawingGroup.ClipPath.Scale(scaleX * PointsPerCssPixel, scaleY * PointsPerCssPixel),
                            clipped => {
                                OfficeTransform contentTransform = OfficeTransform.Translate(
                                    drawingGroup.ContentOffsetX,
                                    drawingGroup.ContentOffsetY);
                                if (contentTransform == OfficeTransform.Identity) {
                                    AddElements(clipped, nestedDrawing.Elements);
                                } else {
                                    OfficeTransform pageContentTransform = pageToDrawing
                                        .Then(contentTransform)
                                        .Then(drawingToPage);
                                    clipped.Effect(pageContentTransform, 1D,
                                        nested => AddElements(nested, nestedDrawing.Elements));
                                }
                            });
                    });
                    if (drawingGroup.ActualText == null) {
                        addGroupPaint(target);
                    } else {
                        target.ActualText(
                            drawingGroup.ActualText,
                            global::OfficeIMO.OfficeLength.Points((visual.X + drawingGroup.ActualTextAnchorX * scaleX) * PointsPerCssPixel),
                            global::OfficeIMO.OfficeLength.Points((visual.Y + drawingGroup.ActualTextAnchorY * scaleY) * PointsPerCssPixel),
                            addGroupPaint);
                    }
                    continue;
                }
                if (element is OfficeDrawingEffectGroup effectGroup) {
                    FlushShapes();
                    if (effectGroup.SoftMask != null) {
                        // The shared PDF drawing writer owns mask composition;
                        // a canvas effect carries only transform and opacity.
                        var masked = new OfficeDrawing(source.Width, source.Height) {
                            TextShapingProvider = source.TextShapingProvider,
                            TextShapingLanguage = source.TextShapingLanguage
                        };
                        masked.Fonts.AddRange(source.Fonts);
                        masked.AddEffectDrawing(effectGroup.Drawing, effectGroup.Transform,
                            effectGroup.BlendMode, effectGroup.SoftMask, effectGroup.Opacity);
                        masked.RewriteLinks(uri => {
                            string normalized = IsFragmentLink(uri) ? "#" + DecodeFragmentName(uri.Substring(1)) : uri;
                            if (linkTargets?.Include(normalized, visual.Source) == false) return null;
                            return IsFragmentLink(normalized)
                                ? "#" + Uri.EscapeDataString(MapNamedDestination(normalized.Substring(1)))
                                : normalized;
                        }, cancellationToken);
                        masked.RewriteTextFonts(text => ResolveDrawingTextFont(text, webFonts), cancellationToken);
                        target.DrawingForClippedRendering(masked, originX, originY,
                            visual.Width * PointsPerCssPixel, visual.Height * PointsPerCssPixel);
                        continue;
                    }
                    OfficeTransform pageTransform = pageToDrawing
                        .Then(effectGroup.Transform)
                        .Then(drawingToPage);
                    OfficeDrawing nestedDrawing = effectGroup.Drawing;
                    target.Effect(pageTransform, effectGroup.Opacity, effectGroup.BlendMode,
                        nested => AddElements(nested, nestedDrawing.Elements));
                    continue;
                }
                if (element is OfficeDrawingTilingPattern tilingPattern) {
                    FlushShapes();
                    OfficeDrawing tileDrawing = tilingPattern.Tile;
                    OfficeImagePlacement area = tilingPattern.Area;
                    double clipX = (visual.X + (area.X * scaleX)) * PointsPerCssPixel;
                    double clipY = (visual.Y + (area.Y * scaleY)) * PointsPerCssPixel;
                    double clipWidth = area.Width * scaleX * PointsPerCssPixel;
                    double clipHeight = area.Height * scaleY * PointsPerCssPixel;
                    target.SourceClip(clipX, clipY, clipWidth, clipHeight, clipped => {
                        foreach (OfficeTransform tileTransform in tilingPattern.GetTileTransforms()) {
                            cancellationToken.ThrowIfCancellationRequested();
                            OfficeTransform pageTransform = pageToDrawing
                                .Then(tileTransform)
                                .Then(drawingToPage);
                            clipped.Effect(pageTransform, tilingPattern.Opacity,
                                nested => AddElements(nested, tileDrawing.Elements));
                        }
                    });
                    continue;
                }
                if (element is OfficeDrawingImage image) {
                    FlushShapes();
                    PdfCore.PdfCanvasImageResource? imageResource = imageResources.GetOrCreate(
                        image.EncodedBytes, image.ContentType);
                    if (imageResource == null) continue;
                    PdfCore.PdfImageStyle? imageStyle = image.Projection.HasCrop
                        ? new PdfCore.PdfImageStyle {
                            Crop = new global::OfficeIMO.OfficeImageSourceCrop(
                                image.Projection.SourceCrop.Left,
                                image.Projection.SourceCrop.Top,
                                image.Projection.SourceCrop.Right,
                                image.Projection.SourceCrop.Bottom)
                        }
                        : null;
                    Action<PdfCore.PdfPageCanvas> addImage = imageTarget => imageTarget.ImageShared(
                        imageResource,
                        (visual.X + image.Projection.X * scaleX) * PointsPerCssPixel,
                        (visual.Y + image.Projection.Y * scaleY) * PointsPerCssPixel,
                        image.Projection.Width * scaleX * PointsPerCssPixel,
                        image.Projection.Height * scaleY * PointsPerCssPixel,
                        imageStyle,
                        altText: string.IsNullOrWhiteSpace(image.AltText) ? null : image.AltText);
                    OfficeTransform imageTransform = image.Projection.CreateFrameTransform().CreateDestinationTransform();
                    if (imageTransform == OfficeTransform.Identity && image.Opacity >= 1D) {
                        addImage(target);
                    } else {
                        OfficeTransform pageImageTransform = pageToDrawing.Then(imageTransform).Then(drawingToPage);
                        target.Effect(pageImageTransform, image.Opacity, addImage);
                    }
                    continue;
                }
                if (element is OfficeDrawingLink link) {
                    FlushShapes();
                    string uri = IsFragmentLink(link.Uri) ? "#" + DecodeFragmentName(link.Uri.Substring(1)) : link.Uri;
                    if (linkTargets?.Include(uri, visual.Source) == false) continue;
                    double linkX = (visual.X + link.X * scaleX) * PointsPerCssPixel;
                    double linkY = (visual.Y + link.Y * scaleY) * PointsPerCssPixel;
                    double linkWidth = link.Width * scaleX * PointsPerCssPixel;
                    double linkHeight = link.Height * scaleY * PointsPerCssPixel;
                    if (IsFragmentLink(link.Uri)) {
                        target.LinkToNamedDestination(
                            MapNamedDestination(uri.Substring(1)),
                            global::OfficeIMO.OfficeLength.Points(linkX),
                            global::OfficeIMO.OfficeLength.Points(linkY),
                            global::OfficeIMO.OfficeLength.Points(linkWidth),
                            global::OfficeIMO.OfficeLength.Points(linkHeight),
                            link.AltText);
                    } else {
                        OfficeShape linkArea = OfficeShape.Rectangle(linkWidth, linkHeight);
                        linkArea.FillColor = null;
                        linkArea.StrokeColor = null;
                        target.Shape(linkArea, global::OfficeIMO.OfficeLength.Points(linkX), global::OfficeIMO.OfficeLength.Points(linkY), style: new PdfCore.PdfDrawingStyle { Decorative = true }, linkUri: link.Uri, linkContents: link.AltText);
                    }
                    continue;
                }
                if (element is not OfficeDrawingText text || text.Text.Length == 0) continue;
                FlushShapes();
                double textY = visual.Y + text.Y * scaleY;
                var projectedText = new HtmlRenderText(
                    text.RasterText,
                    visual.X + text.X * scaleX,
                    textY,
                    text.Width * scaleX,
                    text.Height * scaleY,
                    text.Font.WithSize(text.Font.Size * scaleY),
                    text.Color ?? OfficeColor.Black,
                    text.Alignment,
                    (text.LineHeight ?? text.Font.Size * 1.2D) * scaleY,
                    paintOrder: 0,
                    linkUri: null,
                    source: visual.Source,
                    semanticRole: "span",
                    layoutY: textY,
                    semanticNodeId: null,
                    textAdvanceWidth: text.TextAdvanceWidth * scaleX,
                    underlineStyle: text.UnderlineStyle,
                    strikethroughStyle: text.StrikethroughStyle,
                    baseline: text.Baseline,
                    baselineLevel: text.BaselineLevel,
                    baselineScale: text.BaselineScale,
                    // Drawing baseline offsets move ink within its frame; they must not
                    // translate the frame/clip as a CSS script displacement would.
                    baselineOffset: 0D,
                    decorationColor: text.DecorationColor,
                    featureSettings: text.FeatureSettings,
                    fontPalette: text.FontPalette,
                    fontDescriptor: text.Font.Face)
                    .WithPreparedShaping(text.PreparedShaping != null &&
                        string.Equals(text.RasterText, text.PreparedShaping.Text, StringComparison.Ordinal)
                            ? text.PreparedShaping : null);
                void AddDrawingText(PdfCore.PdfPageCanvas textTarget) => AddText(textTarget, projectedText, webFonts, conversionReport,
                    visual.X + visual.Width, asSpan: true, logicalTextOwned: text.Text != text.RasterText, cancellationToken,
                    baselineFontSize: Math.Max(0.001D, (text.Font.Size + text.BaselineOffset) * scaleY),
                    preservePositionedFrame: true);
                if (text.Text == text.RasterText) AddDrawingText(target);
                else target.ActualText(text.Text, AddDrawingText);
            }
            FlushShapes();
        }

        if (source.Elements.Count == 0) return;
        // An SVG image is its own surface: its blend modes must not reach the page underneath.
        bool isolate = !visual.BlendsWithBackdrop && ContainsBlendMode(source);
        void AddRoot(PdfCore.PdfPageCanvas target) {
            if (isolate) target.IsolatedGroup(group => AddElements(group, source.Elements));
            else AddElements(target, source.Elements);
        }
        if (string.IsNullOrWhiteSpace(visual.AltText)) {
            AddRoot(canvas);
        } else {
            canvas.Figure(visual.AltText!, AddRoot, visual.SemanticSourceOrder);
        }
        double linkX = visual.ImageX * PointsPerCssPixel;
        double linkY = visual.ImageY * PointsPerCssPixel;
        double linkWidth = visual.ImageWidth * PointsPerCssPixel;
        double linkHeight = visual.ImageHeight * PointsPerCssPixel;
        if (fragmentLink) {
            canvas.LinkToNamedDestination(
                MapNamedDestination(visual.LinkUri!.Substring(1)),
                global::OfficeIMO.OfficeLength.Points(linkX),
                global::OfficeIMO.OfficeLength.Points(linkY),
                global::OfficeIMO.OfficeLength.Points(linkWidth),
                global::OfficeIMO.OfficeLength.Points(linkHeight),
                visual.Source);
        } else if (visual.LinkUri != null && !suppressLink) {
            // The HTML anchor covers the visible drawing viewport, including whitespace
            // between SVG shapes. Nested groups may clip their own paint and annotations.
            OfficeShape linkArea = OfficeShape.Rectangle(linkWidth, linkHeight);
            linkArea.FillColor = null;
            linkArea.StrokeColor = null;
            canvas.Shape(linkArea, global::OfficeIMO.OfficeLength.Points(linkX), global::OfficeIMO.OfficeLength.Points(linkY), style: new PdfCore.PdfDrawingStyle { Decorative = true }, linkUri: visual.LinkUri, linkContents: visual.Source);
        }
    }

    /// <summary>
    /// The shared PDF drawing writer selects faces by family, bold and italic only. Naming the resolved
    /// face's own resource family keeps the requested weight, stretch and slant.
    /// </summary>
    private static OfficeFontInfo ResolveDrawingTextFont(OfficeDrawingText text, RegisteredWebFonts webFonts) =>
        text.PreparedShaping == null
        && webFonts.Faces.TryResolveFaceForText(text.RasterText, text.Font.FamilyName, out OfficeFontFace? face, text.Font.Face)
        && webFonts.Options.HasNamedFontFamily(face!.ResourceFamilyName)
            ? text.Font.WithFamilyName(face.ResourceFamilyName)
            : text.Font;
}
