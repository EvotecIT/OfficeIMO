using System.Globalization;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.Pdf;

public static partial class PowerPointPdfConverterExtensions {
    private static void RenderSlide(PdfCore.PdfDocument pdf, PptCore.PowerPointSlide slide, int slideNumber, double pageWidth, double pageHeight, PowerPointPdfExportOptions options) {
        pdf.Canvas(canvas => {
            canvas.NamedDestination(PptCore.PowerPointHyperlinkResolver.GetSlideDestinationName(slideNumber), global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0));
            RenderSlideBackground(canvas, slide, slideNumber, pageWidth, pageHeight, options);

            RenderShapes(canvas, slide.GetInheritedShapesForExport(), slideNumber, pageWidth, pageHeight, options, warnInvalidBounds: false, groupDepth: 0);
            RenderShapes(canvas, slide.ShapesForExport, slideNumber, pageWidth, pageHeight, options, warnInvalidBounds: true, groupDepth: 0);
        });
    }

    private static void RenderNotesPages(PdfCore.PdfDocument pdf, PptCore.PowerPointDocument presentation,
        double pageWidth, double pageHeight, PowerPointPdfExportOptions options) {
        List<(PptCore.PowerPointSlide Slide, int Number)> slides = GetVisibleSlides(presentation, options);
        if (slides.Count == 0) {
            RenderEmptySlide(pdf, pageWidth, pageHeight);
            return;
        }
        const double margin = 54D;
        const double notesGap = 48D;
        const double minimumNotesHeight = 36D;
        double availableWidth = pageWidth - margin * 2D;
        double availableHeight = pageHeight - margin * 2D;
        double slideAspect = presentation.SlideSize.Width.ToPoints() / presentation.SlideSize.Height.ToPoints();
        double slideWidth = Math.Min(availableWidth, (availableHeight - notesGap - minimumNotesHeight) * slideAspect);
        double slideHeight = slideWidth / slideAspect;
        double slideLeft = margin + (availableWidth - slideWidth) / 2D;
        double notesTop = margin + slideHeight + notesGap;
        for (int index = 0; index < slides.Count; index++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (index > 0) pdf.PageBreak();
            var item = slides[index];
            pdf.Canvas(canvas => {
                RenderSnapshotThumbnail(canvas, item.Slide, item.Number, slideLeft, margin, slideWidth,
                    slideHeight, options);
                canvas.Text("Slide " + item.Number.ToString(CultureInfo.InvariantCulture), global::OfficeIMO.OfficeLength.Points(margin),
                    global::OfficeIMO.OfficeLength.Points(margin + slideHeight + 18D), global::OfficeIMO.OfficeLength.Points(availableWidth), global::OfficeIMO.OfficeLength.Points(18D), fontSize: global::OfficeIMO.OfficeLength.Points(10D),
                    color: global::OfficeIMO.OfficeColor.FromRgb(80, 86, 96));
                string notes = string.Empty;
                if (options.Includes(PowerPointPdfContent.SpeakerNotes)) item.Slide.Notes.TryGetText(out notes);
                RenderSpeakerNotes(canvas, string.IsNullOrWhiteSpace(notes) ? "No speaker notes." : notes,
                    margin, notesTop, availableWidth,
                    pageHeight - margin - notesTop, 12D,
                    global::OfficeIMO.OfficeColor.FromRgb(35, 42, 52), item.Number, options);
            });
        }
    }

    private static void RenderHandoutPages(PdfCore.PdfDocument pdf, PptCore.PowerPointDocument presentation,
        double pageWidth, double pageHeight, PowerPointPdfExportOptions options) {
        List<(PptCore.PowerPointSlide Slide, int Number)> slides = GetVisibleSlides(presentation, options);
        if (slides.Count == 0) {
            RenderEmptySlide(pdf, pageWidth, pageHeight);
            return;
        }
        int perPage = options.HandoutSlidesPerPage;
        for (int pageStart = 0, pageIndex = 0; pageStart < slides.Count; pageStart += perPage, pageIndex++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (pageIndex > 0) pdf.PageBreak();
            List<(PptCore.PowerPointSlide Slide, int Number)> pageSlides = slides.Skip(pageStart)
                .Take(perPage).ToList();
            pdf.Canvas(canvas => RenderHandoutPage(canvas, presentation, pageSlides, pageWidth, pageHeight, options));
        }
    }

    private static void RenderHandoutPage(PdfCore.PdfPageCanvas canvas,
        PptCore.PowerPointDocument presentation,
        IReadOnlyList<(PptCore.PowerPointSlide Slide, int Number)> slides,
        double pageWidth, double pageHeight, PowerPointPdfExportOptions options) {
        const double margin = 36D;
        const double gutter = 18D;
        if (options.HandoutSlidesPerPage == 3) {
            double rowHeight = (pageHeight - margin * 2D - gutter * 2D) / 3D;
            double thumbColumnWidth = (pageWidth - margin * 2D - gutter) * 0.46D;
            for (int index = 0; index < slides.Count; index++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                double top = margin + index * (rowHeight + gutter);
                double thumbHeight = Math.Min(rowHeight - 18D, thumbColumnWidth *
                    presentation.SlideSize.Height.ToPoints() / presentation.SlideSize.Width.ToPoints());
                double thumbWidth = thumbHeight * presentation.SlideSize.Width.ToPoints() /
                    presentation.SlideSize.Height.ToPoints();
                RenderSnapshotThumbnail(canvas, slides[index].Slide, slides[index].Number,
                    margin + (thumbColumnWidth - thumbWidth) / 2D, top, thumbWidth, thumbHeight, options);
                string notes = string.Empty;
                if (options.Includes(PowerPointPdfContent.SpeakerNotes)) slides[index].Slide.Notes.TryGetText(out notes);
                string noteText = string.IsNullOrWhiteSpace(notes)
                    ? "Slide " + slides[index].Number.ToString(CultureInfo.InvariantCulture) +
                      Environment.NewLine + "________________________________" + Environment.NewLine +
                      "________________________________" + Environment.NewLine + "________________________________"
                    : "Slide " + slides[index].Number.ToString(CultureInfo.InvariantCulture) +
                      Environment.NewLine + notes;
                RenderSpeakerNotes(canvas, noteText, margin + thumbColumnWidth + gutter, top,
                    pageWidth - margin * 2D - thumbColumnWidth - gutter, rowHeight,
                    9D, global::OfficeIMO.OfficeColor.FromRgb(55, 62, 72), slides[index].Number, options);
            }
            return;
        }

        (int columns, int rows) = GetHandoutGrid(options.HandoutSlidesPerPage);
        double cellWidth = (pageWidth - margin * 2D - gutter * (columns - 1)) / columns;
        double cellHeight = (pageHeight - margin * 2D - gutter * (rows - 1)) / rows;
        for (int index = 0; index < slides.Count; index++) {
            options.CancellationToken.ThrowIfCancellationRequested();
            int row = index / columns;
            int column = index % columns;
            double left = margin + column * (cellWidth + gutter);
            double top = margin + row * (cellHeight + gutter);
            double notesHeight = options.Includes(PowerPointPdfContent.SpeakerNotes) ? Math.Min(36D, cellHeight * 0.22D) : 0D;
            double labelHeight = 14D;
            double thumbnailAreaHeight = cellHeight - labelHeight - notesHeight;
            double thumbHeight = Math.Min(thumbnailAreaHeight, cellWidth *
                presentation.SlideSize.Height.ToPoints() / presentation.SlideSize.Width.ToPoints());
            double thumbWidth = thumbHeight * presentation.SlideSize.Width.ToPoints() /
                presentation.SlideSize.Height.ToPoints();
            RenderSnapshotThumbnail(canvas, slides[index].Slide, slides[index].Number,
                left + (cellWidth - thumbWidth) / 2D, top, thumbWidth, thumbHeight, options);
            canvas.Text("Slide " + slides[index].Number.ToString(CultureInfo.InvariantCulture),
                global::OfficeIMO.OfficeLength.Points(left), global::OfficeIMO.OfficeLength.Points(top + thumbHeight + 2D), global::OfficeIMO.OfficeLength.Points(cellWidth), global::OfficeIMO.OfficeLength.Points(labelHeight), fontSize: global::OfficeIMO.OfficeLength.Points(8D),
                color: global::OfficeIMO.OfficeColor.FromRgb(80, 86, 96), alignment: global::OfficeIMO.OfficeAlignment.Center);
            if (notesHeight > 0D && slides[index].Slide.Notes.TryGetText(out string notes) &&
                !string.IsNullOrWhiteSpace(notes)) {
                RenderSpeakerNotes(canvas, notes, left, top + thumbHeight + labelHeight + 2D, cellWidth, notesHeight,
                    7D, global::OfficeIMO.OfficeColor.FromRgb(55, 62, 72), slides[index].Number, options);
            }
        }
    }

    private static void RenderSnapshotThumbnail(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointSlide slide,
        int slideNumber, double x, double y, double width, double height, PowerPointPdfExportOptions options) {
        var size = slide.OwnerDocument!.SlideSize;
        canvas.NamedDestination(PptCore.PowerPointHyperlinkResolver.GetSlideDestinationName(slideNumber), global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y));
        // Draw the canonical slide directly under a thumbnail transform. Reading
        // an image snapshot here would discard PDF links and text semantics.
        canvas.Clip(global::OfficeIMO.OfficeLength.Points(x), global::OfficeIMO.OfficeLength.Points(y), global::OfficeIMO.OfficeLength.Points(width), global::OfficeIMO.OfficeLength.Points(height), clipped =>
            clipped.Effect(new OfficeTransform(width / size.Width.ToPoints(), 0D, 0D, height / size.Height.ToPoints(), x, y), 1D, target => {
                RenderSlideBackground(target, slide, slideNumber, size.Width.ToPoints(), size.Height.ToPoints(), options);
                RenderShapes(target, slide.GetInheritedShapesForExport(), slideNumber, size.Width.ToPoints(), size.Height.ToPoints(),
                    options, warnInvalidBounds: false, groupDepth: 0);
                RenderShapes(target, slide.ShapesForExport, slideNumber, size.Width.ToPoints(), size.Height.ToPoints(),
                    options, warnInvalidBounds: true, groupDepth: 0);
            }));
    }

    private static List<(PptCore.PowerPointSlide Slide, int Number)> GetVisibleSlides(
        PptCore.PowerPointDocument presentation, PowerPointPdfExportOptions options) {
        var slides = new List<(PptCore.PowerPointSlide, int)>();
        for (int index = 0; index < presentation.Slides.Count; index++) {
            PptCore.PowerPointSlide slide = presentation.Slides[index];
            if (!options.IncludesSlide(slide)) continue;
            slides.Add((slide, index + 1));
        }
        return slides;
    }

    private static (int Columns, int Rows) GetHandoutGrid(int slidesPerPage) {
        switch (slidesPerPage) {
            case 1: return (1, 1);
            case 2: return (1, 2);
            case 4: return (2, 2);
            case 6: return (2, 3);
            case 9: return (3, 3);
            default: return (1, 3);
        }
    }

    private static void RenderEmptySlide(PdfCore.PdfDocument pdf, double pageWidth, double pageHeight) {
        pdf.Canvas(canvas => RenderFallbackBackground(canvas, pageWidth, pageHeight));
    }

    private static void RenderSlideBackground(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointSlide slide, int slideNumber, double pageWidth, double pageHeight, PowerPointPdfExportOptions options) {
        if (!options.Includes(PowerPointPdfContent.SlideBackgrounds)) {
            RenderFallbackBackground(canvas, pageWidth, pageHeight);
            return;
        }

        PptCore.PowerPointSlideBackground background;
        try {
            background = slide.GetBackground(options.ImageBudget.GetNextReadLimit, (bytes, effects) => options.ImageBudget.Recolor(bytes, effects, options.CancellationToken));
            options.ImageBudget.Consume(background.ImageByteLength);
        } catch (Exception exception) when (exception is OfficeLimitExceededException or InvalidOperationException ||
            exception is InvalidDataException invalid && OfficeIMO.Core.Internal.OfficeStreamReader.IsSizeLimitException(invalid)) {
            AddWarning(options, slideNumber, "embedded-image-limit", exception.Message, lossKind: OfficeConversionLossKind.Omission);
            RenderFallbackBackground(canvas, pageWidth, pageHeight);
            return;
        }
        if (background.Kind == PptCore.PowerPointSlideBackgroundKind.SolidColor) {
            OfficeColor? color = background.Color;
            if (color.HasValue) {
                RenderBackgroundShape(canvas, pageWidth, pageHeight, color.Value, fillGradient: null);
                return;
            }

            AddWarning(options, slideNumber, "invalid-slide-background-color", "Used a white fallback because the PowerPoint slide background color could not be parsed.", lossKind: OfficeConversionLossKind.Omission);
        } else if (background.Kind == PptCore.PowerPointSlideBackgroundKind.Image && background.ToBytes() is { } backgroundImage) {
            RenderFallbackBackground(canvas, pageWidth, pageHeight);
            try {
                var imageStyle = new PdfCore.PdfImageStyle { Fit = OfficeImageFit.Stretch };
                if (background.ImageCrop.HasCrop) {
                    imageStyle.Crop = new global::OfficeIMO.OfficeImageSourceCrop(background.ImageCrop.Left, background.ImageCrop.Top, background.ImageCrop.Right, background.ImageCrop.Bottom);
                }

                canvas.Image(
                    backgroundImage,
                    global::OfficeIMO.OfficeLength.Points(0),
                    global::OfficeIMO.OfficeLength.Points(0),
                    global::OfficeIMO.OfficeLength.Points(pageWidth),
                    global::OfficeIMO.OfficeLength.Points(pageHeight),
                    style: imageStyle,
                    altText: "PowerPoint slide background");
                WarnAboutStoredColors();
                return;
            } catch (Exception ex) {
                AddWarning(options, slideNumber, "unsupported-slide-background-image", "Used a white fallback because the PowerPoint slide background image could not be embedded as a PDF image: " + ex.Message, lossKind: OfficeConversionLossKind.Omission);
                return;
            }
        } else if (background.Kind == PptCore.PowerPointSlideBackgroundKind.LinearGradient) {
            OfficeLinearGradient? gradient = CreateLinearGradient(background.GradientStartColor, background.GradientEndColor, background.GradientAngleDegrees ?? 0D);
            if (gradient != null) {
                OfficeColor fallbackColor = gradient.Stops[0].Color;
                RenderBackgroundShape(canvas, pageWidth, pageHeight, fallbackColor, gradient);
                return;
            }

            AddWarning(options, slideNumber, "invalid-slide-background-gradient", "Used a white fallback because the PowerPoint slide background gradient colors could not be parsed.", lossKind: OfficeConversionLossKind.Omission);
        } else if (background.Tiles is { } tiles && tiles.Place(pageWidth, pageHeight) is { } corners) {
            RenderFallbackBackground(canvas, pageWidth, pageHeight);
            try {
                PdfCore.PdfCanvasImageResource image = PdfCore.PdfCanvasImageResource.Create(tiles.Image);
                canvas.Clip(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(pageWidth), OfficeLength.Points(pageHeight), target => {
                    foreach (OfficePoint corner in corners) {
                        target.ImageShared(image, corner.X, corner.Y, tiles.Width, tiles.Height,
                            style: new PdfCore.PdfImageStyle { Fit = OfficeImageFit.Stretch }, altText: "PowerPoint slide background");
                    }
                });
                WarnAboutStoredColors();
            } catch (Exception ex) {
                AddWarning(options, slideNumber, "unsupported-slide-background-image", "Used a white fallback because the PowerPoint slide background image could not be embedded as a PDF image: " + ex.Message, lossKind: OfficeConversionLossKind.Omission);
            }
            return;
        } else if (background.Kind == PptCore.PowerPointSlideBackgroundKind.Unsupported) {
            AddWarning(options, slideNumber, "unsupported-slide-background", "Used a white fallback because " + (background.UnsupportedReason ?? "the PowerPoint slide background is not supported."), lossKind: OfficeConversionLossKind.Omission);
        }

        RenderFallbackBackground(canvas, pageWidth, pageHeight);

        void WarnAboutStoredColors() {
            if (background.KeepsStoredColors)
                AddWarning(options, slideNumber, PptCore.PowerPointImageExportDiagnosticCodes.UnsupportedSlideBackground,
                    "Rendered the picture of a PowerPoint slide background without some of its color changes.", lossKind: OfficeConversionLossKind.Approximation);
        }
    }

    private static void RenderFallbackBackground(PdfCore.PdfPageCanvas canvas, double pageWidth, double pageHeight) {
        RenderBackgroundShape(canvas, pageWidth, pageHeight, OfficeColor.Transparent, fillGradient: null);
    }

    private static void RenderBackgroundShape(PdfCore.PdfPageCanvas canvas, double pageWidth, double pageHeight, OfficeColor fillColor, OfficeLinearGradient? fillGradient) {
        OfficeShape background = OfficeShape.Rectangle(pageWidth, pageHeight);
        background.FillColor = fillColor;
        background.FillGradient = fillGradient?.Clone();
        background.StrokeWidth = 0D;
        canvas.Shape(background, global::OfficeIMO.OfficeLength.Points(0), global::OfficeIMO.OfficeLength.Points(0));
    }

    private static string ApplyPowerPointDisplayCase(
        string text,
        OfficeCapitalization? capitalization,
        string? language,
        PowerPointPdfExportOptions options,
        int slideNumber) {
        if (capitalization is not (OfficeCapitalization.AllCaps or OfficeCapitalization.SmallCaps)) {
            return text;
        }

        if (capitalization == OfficeCapitalization.SmallCaps) {
            AddWarning(options, slideNumber, "small-caps-approximation", "Rendered PowerPoint small caps as uppercase because PDF text runs do not provide native small-cap glyph substitution.");
        }

        return OfficeTextCaseTransformer.Apply(text, OfficeTextCase.Uppercase, ResolvePowerPointRunCulture(language));
    }

    private static CultureInfo ResolvePowerPointRunCulture(string? language) {
        if (string.IsNullOrWhiteSpace(language)) return CultureInfo.InvariantCulture;
        try {
            return CultureInfo.GetCultureInfo(language);
        } catch (CultureNotFoundException) {
            return CultureInfo.InvariantCulture;
        }
    }

    private static OfficeTextDecorationStyle MapPowerPointUnderline(string? style) => style switch {
        null or "none" => OfficeTextDecorationStyle.None,
        "dbl" or "wavyDbl" => OfficeTextDecorationStyle.Double,
        "dotted" or "dottedHeavy" => OfficeTextDecorationStyle.Dotted,
        "wavy" or "wavyHeavy" => OfficeTextDecorationStyle.Wavy,
        "dash" or "dashHeavy" or "dashLong" or "dashLongHeavy" or "dotDash" or "dotDashHeavy" or
            "dotDotDash" or "dotDotDashHeavy" => OfficeTextDecorationStyle.Dashed,
        _ => OfficeTextDecorationStyle.Single
    };

    private static global::OfficeIMO.OfficeTextBaseline MapPowerPointBaseline(
        double? baselinePercent,
        PowerPointPdfExportOptions options,
        int slideNumber) {
        if (baselinePercent.HasValue && baselinePercent.Value != 0D &&
            Math.Abs(baselinePercent.Value - 30D) > 0.0001D &&
            Math.Abs(baselinePercent.Value + 25D) > 0.0001D &&
            !options.Warnings.Any(warning => warning.SlideNumber == slideNumber && warning.Code == "baseline-percent-approximation")) {
            AddWarning(options, slideNumber, "baseline-percent-approximation",
                "Rendered a native PowerPoint baseline percentage using the PDF superscript or subscript geometry; the exact authored percentage is not representable.");
        }

        return baselinePercent switch {
            > 0D => global::OfficeIMO.OfficeTextBaseline.Superscript,
            < 0D => global::OfficeIMO.OfficeTextBaseline.Subscript,
            _ => global::OfficeIMO.OfficeTextBaseline.Normal
        };
    }

    private static void RenderPicture(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointImage picture, double x, double y, double width, double height, int slideNumber, PowerPointPdfExportOptions options, PptCore.PowerPointShape? frame = null) {
        // The preview of an embedded object fills the frame of the object.
        frame ??= picture;
        try {
            PdfCore.PdfImageStyle style = new();
            OfficeImageSourceCrop crop = picture.Crop;
            if (crop.HasCrop) {
                style.Crop = new global::OfficeIMO.OfficeImageSourceCrop(crop.Left, crop.Top, crop.Right, crop.Bottom);
            } else {
                style.Fit = options.PictureFit;
            }

            Uri? hyperlink = picture.ClickHyperlink;
            string? linkUri = null;
            if (hyperlink != null && hyperlink.IsAbsoluteUri) {
                linkUri = hyperlink.AbsoluteUri;
            }
            string? destination = ResolveSlideLinkDestination(hyperlink, slideNumber, options, "picture");

            var diagnostics = new List<OfficeDiagnostic>();
            PptCore.PowerPointShapePaintContext context = CreatePaintContext(picture, x, y, diagnostics, options);
            byte[] storedBytes = picture.GetImageBytes(options.ImageBudget.Read);
            byte[]? raster = null;
            byte[] imageBytes = PptCore.PowerPointSlideImageRenderer.RecolorPicture(picture, storedBytes, context,
                () => raster = PptCore.PowerPointSlideImageRenderer.ReadRasterFallback(picture, options.ImageBudget));
            // An SVG picture is parsed once here and drawn as vectors. One the PDF writer cannot draw
            // still exports through its raster fallback, read within what remains of the conversion's image budget.
            // A damaged SVG part that no longer identifies as SVG takes the fallback too.
            string? svgReason = "the SVG part is not recognizable SVG.";
            if (PdfCore.PdfDocument.IsSvgImage(imageBytes, out _) &&
                PdfCore.PdfDocument.TryPrepareImageKeepingSvg(imageBytes, default, out byte[] svg, out _, out svgReason)) {
                imageBytes = svg;
            } else if (ReferenceEquals(imageBytes, storedBytes) && (raster != null || picture.TryGetRasterFallback(options.ImageBudget.Read, out raster))) {
                imageBytes = raster;
                AddWarning(options, slideNumber, OfficeDiagnosticCodes.SvgImageRasterFallback,
                    "A PowerPoint SVG picture could not be drawn as vectors, so its stored raster fallback was exported. " + svgReason,
                    lossKind: OfficeConversionLossKind.Approximation);
            } else if (raster != null && !ReferenceEquals(imageBytes, storedBytes)) {
                AddWarning(options, slideNumber, OfficeDiagnosticCodes.SvgImageRasterFallback,
                    "A recolored PowerPoint SVG picture was exported from its stored raster fallback.",
                    lossKind: OfficeConversionLossKind.Approximation);
            }
            AddPowerPointImageAspectRatioDiagnostic(options, slideNumber, imageBytes, crop, style.Fit, x, y, width, height);

            if (PptCore.PowerPointSlideImageRenderer.HasPictureAppearance(picture)) {
                if (!PdfCore.PdfDocument.TryPrepareImageKeepingSvg(imageBytes, options.CancellationToken, out byte[] prepared, out OfficeImageInfo? info, out string? invalid) || info == null)
                    throw new NotSupportedException(invalid);
                OfficeImagePlacement placement = OfficeImagePlacement.Fit(info.Width, info.Height, 0D, 0D, width, height, crop.HasCrop ? OfficeImageFit.Stretch : options.PictureFit);
                OfficeDrawing? drawing = PptCore.PowerPointSlideImageRenderer.CreatePictureDrawing(picture, prepared, null, placement, width, height, context, null, out string? reason, frame);
                if (drawing == null) throw new NotSupportedException(reason);
                RenderShapeDrawing(canvas, drawing, x, y, string.IsNullOrWhiteSpace(frame.AltText) ? null : frame.AltText);
                if (linkUri != null) {
                    void Link(PdfCore.PdfPageCanvas target) =>
                        target.DrawingForClippedRendering(new OfficeDrawing(width, height).AddHyperlink(linkUri, 0D, 0D, width, height, frame.AltText), x, y, width, height);
                    var turn = new OfficeImageFrameTransform(frame.Rotation ?? 0D, x + width / 2D, y + height / 2D);
                    if (turn.HasTransform) canvas.Effect(turn.CreateDestinationTransform(), 1D, Link);
                    else Link(canvas);
                }
                AddShapeDiagnostics(diagnostics, slideNumber, options);
                if (destination != null) RenderSlideLinkFrame(canvas, picture, destination, x, y, width, height);
                return;
            }
            AddShapeDiagnostics(diagnostics, slideNumber, options);

            canvas.Image(
                imageBytes,
                global::OfficeIMO.OfficeLength.Points(x),
                global::OfficeIMO.OfficeLength.Points(y),
                global::OfficeIMO.OfficeLength.Points(width),
                global::OfficeIMO.OfficeLength.Points(height),
                style: style,
                linkUri: linkUri,
                linkContents: linkUri != null ? frame.AltText : null,
                altText: frame.AltText,
                rotation: -(frame.Rotation ?? 0D),
                horizontalFlip: frame.HorizontalFlip == true,
                verticalFlip: frame.VerticalFlip == true);
            if (destination != null) RenderSlideLinkFrame(canvas, picture, destination, x, y, width, height);
        } catch (Exception ex) {
            AddLayoutWarning(
                options,
                slideNumber,
                "unsupported-picture",
                "Skipped a PowerPoint picture because it could not be embedded as a PDF image: " + ex.Message,
                PdfCore.PdfLayoutDiagnosticKind.SkippedContent,
                "PowerPointImage",
                "The PowerPoint picture could not be embedded as a PDF image.",
                x,
                y,
                width,
                height);
        }
    }

    /// <summary>Draws the outline of a shape with its fill, line and effects. Returns the reason when it cannot be drawn.</summary>
    private static string? RenderShapeOutline(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointShape shape, double x, double y, double width, double height,
        int slideNumber, PowerPointPdfExportOptions options, OfficeDrawing? text = null) {
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing? drawing = PptCore.PowerPointSlideImageRenderer.CreateShapeDrawing(shape, width, height,
            CreatePaintContext(shape, x, y, diagnostics, options), out string? reason, text: text);
        AddShapeDiagnostics(diagnostics, slideNumber, options);
        if (drawing == null) return reason;
        RenderShapeDrawing(canvas, drawing, x, y, shape.ContainsCustomGeometry ? string.IsNullOrWhiteSpace(shape.Name) ? "PowerPoint custom geometry" : shape.Name : null);
        return null;
    }

    private static void RenderShapeDrawing(PdfCore.PdfPageCanvas canvas, OfficeDrawing drawing, double x, double y, string? altText) {
        if (drawing.Elements.Count == 0) return;
        if (altText == null && drawing.Elements.Count == 1 && drawing.Elements[0] is OfficeDrawingShape { X: 0D, Y: 0D } single) {
            canvas.Shape(single.Shape, OfficeLength.Points(x), OfficeLength.Points(y));
            return;
        }
        // Shadows and freeform points may lie outside the frame. PowerPoint draws them there.
        canvas.DrawingForClippedRendering(drawing, x, y, drawing.Width, drawing.Height, style: new PdfCore.PdfDrawingStyle { AltText = altText });
    }

    private static PptCore.PowerPointShapePaintContext CreatePaintContext(PptCore.PowerPointShape shape, double x, double y, List<OfficeDiagnostic> diagnostics, PowerPointPdfExportOptions options) =>
        PptCore.PowerPointSlideImageRenderer.CreatePaintContext(shape, x, y, diagnostics, part => {
            return PdfCore.PdfDocument.TryPrepareImageKeepingSvg(options.ImageBudget.Read(part), options.CancellationToken, out byte[] prepared, out _, out _) ? prepared : null;
        }, options.CancellationToken, options.ImageBudget.Recolor);

    private static void AddShapeDiagnostics(List<OfficeDiagnostic> diagnostics, int slideNumber, PowerPointPdfExportOptions options) {
        foreach (OfficeDiagnostic diagnostic in diagnostics)
            if (diagnostic.LossKind != OfficeConversionLossKind.Approximation ||
                !options.Warnings.Any(warning => warning.SlideNumber == slideNumber && warning.Code == diagnostic.Code && warning.Message == diagnostic.Message))
                AddWarning(options, slideNumber, diagnostic.Code, diagnostic.Message, lossKind: diagnostic.LossKind);
    }

    private static void RenderAutoShape(PdfCore.PdfPageCanvas canvas, PptCore.PowerPointShape shape, double x, double y, double width, double height, int slideNumber, PowerPointPdfExportOptions options) {
        if (RenderShapeOutline(canvas, shape, x, y, width, height, slideNumber, options) is not { } reason) return;
        if (shape.ContainsCustomGeometry) {
            AddLayoutWarning(options, slideNumber, "unsupported-custom-geometry", "Skipped a PowerPoint custom-geometry shape because " + reason + ".",
                PdfCore.PdfLayoutDiagnosticKind.SkippedContent, "PowerPointCustomGeometry", "The custom geometry could not be projected through the shared Drawing renderer.",
                x, y, width, height);
        } else {
            bool connector = shape is PptCore.PowerPointConnector;
            AddWarning(options, slideNumber, connector ? "unsupported-connector" : "unsupported-auto-shape",
                "Skipped a PowerPoint " + (connector ? "connector" : "auto shape") + " because " + reason + ".", lossKind: OfficeConversionLossKind.Omission);
        }
    }

    private static bool TryGetShapeBox(PptCore.PowerPointShape shape, int slideNumber, double pageWidth, double pageHeight, PowerPointPdfExportOptions options, bool warnInvalidBounds, out double x, out double y, out double width, out double height, bool applyPageCulling = true) {
        shape.TryGetExportBoundsPoints(out x, out y, out width, out height);

        bool isLineShape = IsLineShape(shape);
        bool hasRenderableSize = isLineShape
            ? width >= 0D && height >= 0D && (width > 0D || height > 0D)
            : width > 0D && height > 0D;
        // A group's final visible bounds depend on all descendant transforms, not its raw box.
        if (hasRenderableSize && (!applyPageCulling || shape is PptCore.PowerPointGroupShape || IntersectsPage(x, y, width, height, pageWidth, pageHeight))) {
            return true;
        }

        if (warnInvalidBounds) {
            AddWarning(options, slideNumber, "invalid-shape-bounds", "Skipped a PowerPoint shape with non-positive or off-slide PDF bounds.", lossKind: OfficeConversionLossKind.Omission);
        }

        return false;
    }

    private static bool IsLineShape(PptCore.PowerPointShape shape) {
        OfficePresetShapeType? type = shape switch {
            PptCore.PowerPointAutoShape autoShape => autoShape.ShapeType,
            PptCore.PowerPointConnector connection => connection.ShapeType,
            _ => null
        };
        return type == OfficePresetShapeType.Line || type == OfficePresetShapeType.StraightConnector1;
    }

    private static bool IntersectsPage(double x, double y, double width, double height, double pageWidth, double pageHeight) =>
        x + width > 0D && y + height > 0D && x < pageWidth && y < pageHeight;



    private static global::OfficeIMO.OfficeAlignment MapAlign(OfficeIMO.OfficeAlignment? alignment) {
        if (alignment == OfficeIMO.OfficeAlignment.Center) {
            return global::OfficeIMO.OfficeAlignment.Center;
        }

        if (alignment == OfficeIMO.OfficeAlignment.Right) {
            return global::OfficeIMO.OfficeAlignment.Right;
        }

        return global::OfficeIMO.OfficeAlignment.Left;
    }

    private static global::OfficeIMO.OfficeAlignment? MapColumnAlign(OfficeIMO.OfficeAlignment? alignment) {
        if (alignment == OfficeIMO.OfficeAlignment.Center) {
            return global::OfficeIMO.OfficeAlignment.Center;
        }

        if (alignment == OfficeIMO.OfficeAlignment.Right) {
            return global::OfficeIMO.OfficeAlignment.Right;
        }

        if (alignment == OfficeIMO.OfficeAlignment.Left) {
            return global::OfficeIMO.OfficeAlignment.Left;
        }

        return null;
    }

    private static global::OfficeIMO.OfficeTextVerticalAlignment? MapVerticalAlign(global::OfficeIMO.OfficeTextVerticalAlignment? alignment) {
        if (alignment == global::OfficeIMO.OfficeTextVerticalAlignment.Center) {
            return global::OfficeIMO.OfficeTextVerticalAlignment.Center;
        }

        if (alignment == global::OfficeIMO.OfficeTextVerticalAlignment.Bottom) {
            return global::OfficeIMO.OfficeTextVerticalAlignment.Bottom;
        }

        if (alignment == global::OfficeIMO.OfficeTextVerticalAlignment.Top) {
            return global::OfficeIMO.OfficeTextVerticalAlignment.Top;
        }

        return null;
    }

    private static PdfCore.PdfStandardFont? MapFont(string? fontName) {
        if (PdfCore.PdfStandardFontMapper.TryMapFontFamily(fontName, out PdfCore.PdfStandardFont font)) {
            return font;
        }

        return string.IsNullOrWhiteSpace(fontName)
            ? null
            : PdfCore.PdfStandardFont.Helvetica;
    }

    private static OfficeLinearGradient? CreateLinearGradient(OfficeColor? start, OfficeColor? end, double angleDegrees) {
        if (!start.HasValue || !end.HasValue) {
            return null;
        }

        return OfficeLinearGradient.FromAngle(start.Value, end.Value, angleDegrees);
    }

}
