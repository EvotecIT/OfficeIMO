using OfficeIMO.Drawing;
using OfficeIMO.IWork;
using OfficeIMO.IWork.Internal;
using OfficeIMO.PowerPoint.IWork;

namespace OfficeIMO.PowerPoint.IWork;

/// <summary>Projects Apple Keynote sources into editable OfficeIMO PowerPoint presentations.</summary>
public static partial class PowerPointIWorkConverter {
    private static KeynotePowerPointConversion ProjectKeynote(
        IWorkSourceDocument source, IWorkConversionOptions? options = null) {
        CancellationToken cancellationToken = source.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        IWorkConversionOptions settings = IWorkConversionOptions.CreateEffective(options);
        IWorkConversionMode mode = settings.Mode;
        IWorkPreviewAsset? preview = mode == IWorkConversionMode.VisualOnly
            ? source.PreferredRasterPreview
            : null;
        if (mode == IWorkConversionMode.VisualOnly && preview == null) {
            throw new NotSupportedException("The Keynote source has no embedded raster preview.");
        }

        IWorkKeynoteProjection projection = source.ReadKeynote();
        string? destinationLimitation = mode == IWorkConversionMode.VisualOnly
            ? null
            : FindPowerPointProjectionLimitation(projection, settings.KeepPartialEditableContent, cancellationToken);
        bool hasEditableContent = projection.HasEditableContent
            || settings.KeepPartialEditableContent && projection.HasRecoverableContent;
        bool editable = mode != IWorkConversionMode.VisualOnly && hasEditableContent
            && destinationLimitation == null;
        IReadOnlyList<IWorkDiagnostic> destinationDiagnostics =
            (!hasEditableContent || destinationLimitation == null
                ? Array.Empty<IWorkDiagnostic>()
                : new[] { new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                    "IWORK_KEYNOTE_POWERPOINT_DESTINATION_UNSUPPORTED", destinationLimitation) })
            .Concat(editable
                ? FindPowerPointProjectionDiagnostics(projection, cancellationToken)
                : Array.Empty<IWorkDiagnostic>())
            .ToArray();
        if (editable && settings.FindUnacceptedDestinationOmission(destinationDiagnostics) is { } omission) {
            destinationLimitation = omission;
            editable = false;
        }
        if (editable && settings.KeepPartialEditableContent &&
            (!projection.HasEditableContent || projection.Diagnostics.Any(diagnostic =>
                diagnostic.Severity != OfficeDiagnosticSeverity.Information)
                || destinationDiagnostics.Any(diagnostic => diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.Omission))) {
            destinationDiagnostics = destinationDiagnostics.Concat(new[] {
                new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                    "IWORK_PARTIAL_EDITABLE_RECONSTRUCTION",
                    "Recovered editable content was retained under the explicit partial-reconstruction policy; source and destination diagnostics describe incomplete details.")
            }).ToArray();
        }
        if (!editable && mode == IWorkConversionMode.EditableOnly) {
            throw new InvalidDataException(destinationLimitation
                ?? "The Keynote source has no supported editable slides.");
        }

        preview ??= editable ? null : source.PreferredRasterPreview;
        if (!editable && preview == null) {
            throw new NotSupportedException("The Keynote source has no supported editable slides or embedded raster preview.");
        }

        if (!editable) settings.ValidateVisualPreview(preview);

        PowerPointDocument presentation = PowerPointDocument.CreateForImport();
        try {
            IWorkCanvasSize? sourceSlideSize = projection.SlideSize;
            bool useSourceSlideSize = sourceSlideSize != null
                && FitsPresentationSlideMeasurement(sourceSlideSize.WidthPoints)
                && FitsPresentationSlideMeasurement(sourceSlideSize.HeightPoints);
            double canvasWidth = 960d;
            double canvasHeight = 540d;
            if (useSourceSlideSize && sourceSlideSize != null) {
                canvasWidth = sourceSlideSize.WidthPoints;
                canvasHeight = sourceSlideSize.HeightPoints;
                presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(sourceSlideSize.WidthPoints),                    OfficeIMO.OfficeLength.Points(sourceSlideSize.HeightPoints),PowerPointSlideSizeType.Custom);
            }
            if (editable) {
                var slidePairs = new List<(IWorkKeynoteSlide Source, PowerPointSlide Target)>(
                    projection.Slides.Count);
                IReadOnlyList<PowerPointSlide> targetSlides = presentation.AddSlides(projection.Slides.Count,
                    cancellationToken: cancellationToken);
                for (int slideIndex = 0; slideIndex < projection.Slides.Count; slideIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    IWorkKeynoteSlide sourceSlide = projection.Slides[slideIndex];
                    PowerPointSlide slide = targetSlides[slideIndex];
                    if (sourceSlide.Name.Length > 0) slide.Name = sourceSlide.Name;
                    slide.Hidden = sourceSlide.IsSkipped;
                    if (sourceSlide.HasBackgroundFill) {
                        if (sourceSlide.BackgroundColor is { } backgroundColor) slide.BackgroundColor = OfficeColor.FromRgba(backgroundColor.Red, backgroundColor.Green, backgroundColor.Blue, backgroundColor.Alpha);
                        else slide.BackgroundNoFill();
                    }
                    slidePairs.Add((sourceSlide, slide));
                }
                foreach ((IWorkKeynoteSlide sourceSlide, PowerPointSlide slide) in slidePairs) {
                    cancellationToken.ThrowIfCancellationRequested();
                    string? ResolveHyperlink(string? target) => projection.ResolveHyperlink(target, sourceSlide.Index);
                    foreach (IWorkKeynoteDrawable drawable in sourceSlide.Drawables) {
                        cancellationToken.ThrowIfCancellationRequested();
                        switch (drawable.Kind) {
                            case IWorkKeynoteDrawableKind.TextBox:
                                IWorkTextBox textBox = drawable.TextBox!;
                                if (drawable.IsTitlePlaceholder) {
                                    AddRichTextBox(slide, textBox,
                                        canvasWidth * 0.04875d, canvasHeight * 0.06d,
                                        canvasWidth * 0.9d, canvasHeight / 7.5d, cancellationToken, ResolveHyperlink);
                                } else {
                                    AddRichTextBox(slide, textBox,
                                        canvasWidth * 0.06375d, canvasHeight * 0.22d,
                                        canvasWidth * 0.87d, canvasHeight * 0.6533333333333333d, cancellationToken, ResolveHyperlink);
                                }
                                break;
                            case IWorkKeynoteDrawableKind.Table:
                                AddEditableTable(slide, drawable.Table!, cancellationToken, ResolveHyperlink);
                                break;
                            case IWorkKeynoteDrawableKind.Image:
                                AddEditableImage(slide, drawable.Image!, canvasWidth, canvasHeight, ResolveHyperlink);
                                break;
                        }
                    }
                    if (sourceSlide.PresenterNoteContent.Paragraphs.Count > 0) {
                        SetRichPresenterNotes(slide.Notes, sourceSlide.PresenterNoteContent, cancellationToken, ResolveHyperlink);
                    }
                }
            } else {
                PowerPointSlide slide = presentation.AddSlide();
                using var image = new MemoryStream(preview!.GetBytes(), writable: false);
                OfficeImageFormat format = preview.MediaType == "image/png"
                    ? OfficeImageFormat.Png
                    : OfficeImageFormat.Jpeg;
                (double left, double top, double width, double height) = PreviewLayout(preview,
                    canvasWidth / 72d, canvasHeight / 72d);
                PowerPointImage picture = slide.AddImage(image, format, OfficeIMO.OfficeLength.Inches(left), OfficeIMO.OfficeLength.Inches(top), OfficeIMO.OfficeLength.Inches(width), OfficeIMO.OfficeLength.Inches(height));
                picture.Bounds = new PowerPointLayoutBox(OfficeLength.Inches(left), OfficeLength.Inches(top), OfficeLength.Inches(width), OfficeLength.Inches(height));
                picture.AltText = "Visual fallback from the source Keynote package";
            }

            IWorkProjectionKind kind = editable
                ? IWorkProjectionKind.EditableReconstruction
                : IWorkProjectionKind.VisualFallback;
            cancellationToken.ThrowIfCancellationRequested();
            return new KeynotePowerPointConversion(presentation, projection,
                projection.CreateConversionReport(kind, preview, destinationDiagnostics,
                    settings.KeepPartialEditableContent, omitCellComments: editable));
        } catch {
            presentation.Dispose();
            throw;
        }
    }

    private static (double Left, double Top, double Width, double Height) PreviewLayout(
        IWorkPreviewAsset preview, double slideWidth, double slideHeight) {
        double pixelWidth = preview.PixelWidth.GetValueOrDefault(16);
        double pixelHeight = preview.PixelHeight.GetValueOrDefault(9);
        double scale = Math.Min(slideWidth / pixelWidth, slideHeight / pixelHeight);
        double width = pixelWidth * scale;
        double height = pixelHeight * scale;
        return ((slideWidth - width) / 2d, (slideHeight - height) / 2d, width, height);
    }

    private static void AddEditableImage(PowerPointSlide slide, IWorkImageAsset source,
        double canvasWidth, double canvasHeight, Func<string?, string?> resolveHyperlink) {
        if (source.MediaType is not "image/png" and not "image/jpeg") return;
        double left = source.Geometry?.LeftPoints ?? 72;
        double top = source.Geometry?.TopPoints ?? 72;
        double width = source.Geometry?.WidthPoints
            ?? source.PixelWidth.GetValueOrDefault(640) * 72d / 96d;
        double height = source.Geometry?.HeightPoints
            ?? source.PixelHeight.GetValueOrDefault(480) * 72d / 96d;
        if (source.Geometry == null) {
            left = Math.Min(left, Math.Max(0d, canvasWidth - 1d));
            top = Math.Min(top, Math.Max(0d, canvasHeight - 1d));
            double scale = Math.Min(1d, Math.Min(
                Math.Max(1d, canvasWidth - left) / width,
                Math.Max(1d, canvasHeight - top) / height));
            width *= scale;
            height *= scale;
        }
        width = QuantizePositiveEmuPoints(width);
        height = QuantizePositiveEmuPoints(height);
        using var stream = new MemoryStream(source.GetBytes(), writable: false);
        PowerPointImage picture = slide.AddImage(stream,
            source.MediaType == "image/png" ? OfficeImageFormat.Png : OfficeImageFormat.Jpeg,
            OfficeIMO.OfficeLength.Points(left), OfficeIMO.OfficeLength.Points(top), OfficeIMO.OfficeLength.Points(width), OfficeIMO.OfficeLength.Points(height));
        picture.Bounds = new PowerPointLayoutBox(OfficeLength.Points(left), OfficeLength.Points(top), OfficeLength.Points(width), OfficeLength.Points(height));
        if (source.SourceCrop is { HasCrop: true } crop) {
            picture.Crop(crop.Left * 100, crop.Top * 100, crop.Right * 100, crop.Bottom * 100);
        }
        picture.Rotation = source.Geometry?.RotationDegrees;
        picture.AltText = source.AccessibilityDescription;
        if (source.Hyperlink != null
            && Uri.TryCreate(resolveHyperlink(source.Hyperlink), UriKind.RelativeOrAbsolute, out Uri? imageLink)) {
            picture.Hyperlink(imageLink);
        }
    }

    private static string? FindPowerPointProjectionLimitation(IWorkKeynoteProjection projection,
        bool allowPartialEditableReconstruction, CancellationToken cancellationToken) {
        const double MaximumPointMeasurement = int.MaxValue / 12700d;
        const long MaximumDestinationTableCells = 1_000_000;
        long destinationTableCells = 0;
        if (projection.SlideSize is { } slideSize
            && (!FitsPresentationSlideMeasurement(slideSize.WidthPoints)
                || !FitsPresentationSlideMeasurement(slideSize.HeightPoints))) {
            return "The Keynote slide canvas has invalid dimensions.";
        }
        foreach (IWorkKeynoteSlide slide in projection.Slides) {
            IEnumerable<string?> drawableHyperlinks = slide.TextBoxes
                .Select(textBox => textBox.Hyperlink)
                .Concat(slide.TitleBox == null ? Array.Empty<string?>() : new[] { slide.TitleBox.Hyperlink })
                .Concat(slide.Images.Select(image => image.Hyperlink));
            if (drawableHyperlinks.Any(value => IsUnsupportedHyperlink(projection.ResolveHyperlink(value, slide.Index), projection.Slides.Count))
                || SlideText(slide).SelectMany(content => content.Paragraphs)
                    .SelectMany(paragraph => paragraph.Runs)
                    .Select(run => run.Hyperlink)
                    .Concat(slide.Tables.SelectMany(table => table.Cells)
                        .Where(cell => cell.RichText != null)
                        .SelectMany(cell => cell.RichText!.Paragraphs)
                        .SelectMany(paragraph => paragraph.Runs)
                        .Select(run => run.Hyperlink))
                    .Any(value => IsUnsupportedHyperlink(projection.ResolveHyperlink(value, slide.Index), projection.Slides.Count))) {
                return $"Keynote slide {slide.Index} contains a hyperlink that cannot be represented by the PPTX owner.";
            }
            if (slide.TextBoxes.Concat(slide.TitleBox == null ? Array.Empty<IWorkTextBox>() : new[] { slide.TitleBox })
                .Where(box => box.Layout != null).Any(box => !FitsTextCoordinateRange(box.Layout!.LeftInsetPoints)
                    || !FitsTextCoordinateRange(box.Layout.TopInsetPoints) || !FitsTextCoordinateRange(box.Layout.RightInsetPoints)
                    || !FitsTextCoordinateRange(box.Layout.BottomInsetPoints))) {
                return $"Keynote slide {slide.Index} contains text-frame padding outside the PPTX measurement range.";
            }
            if (slide.TextBoxes.Any(box => box.AutoHeightAnchor is { } anchor
                && (!FitsTextCoordinateRange(anchor.LeftPoints)
                    || !FitsTextCoordinateRange(anchor.CenterYPoints)
                    // Reserve room on the negative axis for half a supported frame height.
                    || anchor.CenterYPoints < -MaximumPointMeasurement / 2D
                    || !FitsPositiveMeasurement(anchor.WidthPoints, MaximumPointMeasurement)
                    || OfficeLength.Points(anchor.WidthPoints) <= OfficeLength.Points(box.Layout!.LeftInsetPoints.GetValueOrDefault())
                        + OfficeLength.Points(box.Layout.RightInsetPoints.GetValueOrDefault())))) {
                return $"Keynote slide {slide.Index} contains an auto-height anchor outside the bounded PPTX measurement range.";
            }
            IEnumerable<IWorkGeometry> geometries = slide.TextBoxes
                .Select(textBox => textBox.Geometry)
                .Concat(slide.TitleBox == null ? Array.Empty<IWorkGeometry?>() : new[] { slide.TitleBox.Geometry })
                .Concat(slide.Images.Select(image => image.Geometry))
                .Concat(slide.Tables.Select(table => table.Geometry))
                .Where(geometry => geometry != null)
                .Cast<IWorkGeometry>();
            if (geometries.Any(geometry => !IsFinite(geometry.LeftPoints)
                    || Math.Abs(geometry.LeftPoints) > MaximumPointMeasurement
                    || !IsFinite(geometry.TopPoints)
                    || Math.Abs(geometry.TopPoints) > MaximumPointMeasurement
                    || !FitsPositiveMeasurement(geometry.WidthPoints, MaximumPointMeasurement, allowZero: true)
                    || !FitsPositiveMeasurement(geometry.HeightPoints, MaximumPointMeasurement, allowZero: true))) {
                return $"Keynote slide {slide.Index} contains geometry outside the PPTX measurement range.";
            }
            IEnumerable<IWorkGeometry> rotatedShapes = slide.TextBoxes
                .Select(textBox => textBox.Geometry)
                .Concat(slide.TitleBox == null ? Array.Empty<IWorkGeometry?>() : new[] { slide.TitleBox.Geometry })
                .Concat(slide.Images.Select(image => image.Geometry))
                .Concat(slide.Tables.Select(table => table.Geometry))
                .Where(geometry => geometry != null)
                .Cast<IWorkGeometry>();
            if (rotatedShapes.Any(geometry => !FitsRotation(geometry.RotationDegrees))) {
                return $"Keynote slide {slide.Index} contains rotation outside the PPTX range.";
            }
            if (slide.Images.Any(image => image.Geometry is { } geometry
                    && (geometry.WidthPoints <= 0 || geometry.HeightPoints <= 0))) {
                return $"Keynote slide {slide.Index} contains a zero-sized image that cannot be represented by the PPTX image owner.";
            }
            foreach ((IWorkTextContent content, IWorkTextBox? frame) in SlideTextContexts(slide)) {
                foreach (IWorkTextParagraph paragraph in content.Paragraphs) {
                    if (paragraph.BreakKind is IWorkParagraphBreakKind.Section
                        or IWorkParagraphBreakKind.Layout or IWorkParagraphBreakKind.Page) {
                        return $"Keynote slide {slide.Index} contains a section, layout, or page break that cannot be represented inside PPTX slide text.";
                    }
                    if (paragraph.ListLevel > 8) {
                        return $"Keynote slide {slide.Index} contains a list nesting level outside the PPTX range.";
                    }
                    if (paragraph.ListNumber is < 1 or > 32_767) {
                        return $"Keynote slide {slide.Index} contains a list counter outside the PPTX numbering range.";
                    }
                    if (paragraph.ListLevel >= 0 && paragraph.ListLabel is { Length: > 0 } label
                        && (paragraph.ListMarkerKind == IWorkListMarkerKind.Number
                            ? !TryParseNumbering(label, out _, out _) : label.Length > 1)) {
                        return $"Keynote slide {slide.Index} contains a list marker that cannot be represented by native PPTX numbering.";
                    }
                    IWorkParagraphStyle style = paragraph.Style;
                    if (paragraph.ListLayout != null && !CanApplyListLayout(paragraph)) {
                        return $"Keynote slide {slide.Index} contains marker placement or size outside the qualified PPTX list-layout range.";
                    }
                    if (!allowPartialEditableReconstruction && IWorkTextBoxLayoutReader.HasUnsupportedPagination(style, frame)) {
                        return $"Keynote slide {slide.Index} contains paragraph pagination formatting that the PPTX owner cannot preserve.";
                    }
                    if (!FitsTextCoordinate(style.FirstLineIndentPoints)
                        || !FitsTextCoordinate(style.LeftIndentPoints)
                        || !FitsTextCoordinate(style.RightIndentPoints)
                        || Math.Abs(style.RightIndentPoints.GetValueOrDefault()) > 0.000001d
                        || !FitsSpacing(style.SpaceBeforePoints)
                        || !FitsSpacing(style.SpaceAfterPoints) || !FitsLineSpacing(style.LineSpacingMultiplier)
                        || style.TabStops != null && style.TabStops.Any(tab => !FitsTextCoordinate(tab.PositionPoints))) {
                        return $"Keynote slide {slide.Index} contains paragraph formatting outside the PPTX range.";
                    }
                    IEnumerable<IWorkTextStyle> textStyles = paragraph.Runs.Select(run => run.Style).Concat(new[] { style.TextStyle });
                    if (textStyles.Any(textStyle => textStyle.FontSizePoints is double fontSize
                            && (!IsFinite(fontSize) || fontSize < 1d || fontSize > 4000d
                                || fontSize * 100d != Math.Round(fontSize * 100d,
                                    MidpointRounding.AwayFromZero)))) {
                        return $"Keynote slide {slide.Index} contains a font size outside the PPTX range or hundredth-point precision.";
                    }
                    if (textStyles.Any(textStyle => !CanApplyCharacterTracking(textStyle)))
                        return $"Keynote slide {slide.Index} contains character tracking without a qualified font size or outside the PPTX spacing range.";
                    if (textStyles.Any(textStyle => textStyle.Color is { Alpha: < byte.MaxValue }
                            || textStyle.BackgroundColor is { Alpha: < byte.MaxValue })) {
                        return $"Keynote slide {slide.Index} contains transparent text colors that cannot be represented by the PPTX owner.";
                    }
                }
            }
            foreach (IWorkTable table in slide.Tables) {
                if (!allowPartialEditableReconstruction && table.Cells.Any(cell => cell.Comment != null))
                    return $"Keynote table '{table.Name}' contains cell comments that this PPTX projection cannot preserve.";
                if (!allowPartialEditableReconstruction && (table.HiddenRows.Count > 0 || table.HiddenColumns.Count > 0))
                    return $"Keynote table '{table.Name}' has hidden rows or columns that the PPTX table owner cannot preserve.";
                string? textStyleLimitation = FindTableTextStyleLimitation(table, allowPartialEditableReconstruction);
                if (textStyleLimitation != null) return textStyleLimitation;
                long tableCells = (long)table.RowCount * table.ColumnCount;
                if (table.RowCount == 0 || table.ColumnCount == 0) {
                    return $"Keynote table '{table.Name}' has no rows or columns and cannot be represented by the PPTX table owner.";
                }
                if (table.RowCount > 4096 || table.ColumnCount > 4096
                    || tableCells > 100_000) {
                    return $"Keynote table '{table.Name}' is too large for bounded PPTX table reconstruction.";
                }
                if (destinationTableCells > MaximumDestinationTableCells - tableCells) {
                    return "Keynote tables exceed the bounded PPTX destination cell budget.";
                }
                if (TableBorderWidths(table, cancellationToken).Any(width => Math.Round(width * 12700d) > 20116800d
                    || !allowPartialEditableReconstruction && !IsExactEmu(width)))
                    return $"Keynote table '{table.Name}' has border strokes outside the PPTX line-width range or EMU precision.";
                if (!allowPartialEditableReconstruction && table.ResolveMergedBorders(cancellationToken).Any(merge => !merge.IsUniform))
                    return $"Keynote table '{table.Name}' has varying borders along a merged perimeter that requires explicit partial reconstruction.";
                if (table.Cells.Any(cell => cell.Kind == IWorkCellKind.Formula
                    && (cell.Value == null || !cell.CachedValueIsComplete))) {
                    return $"Keynote table '{table.Name}' contains a formula without a complete cached value that the PPTX owner cannot evaluate.";
                }
                if (table.Cells.Any(cell => cell.Kind == IWorkCellKind.Formula
                    && cell.RichText is { IsComplete: false })) {
                    return $"Keynote table '{table.Name}' contains formula cached text with incomplete formatting that the PPTX owner cannot preserve.";
                }
                if (table.CellPaddings.Any(padding => PaddingPoints(padding)
                    .Any(points => Math.Round(points * 12700d) > int.MaxValue
                        || !allowPartialEditableReconstruction && !IsExactEmu(points)))) {
                    return $"Keynote table '{table.Name}' has cell padding outside the PPTX margin range or EMU precision.";
                }
                if (table.HasPopulatedCoveredMergeCells()) {
                    return $"Keynote table '{table.Name}' contains content in a covered merged cell that the PPTX owner cannot preserve.";
                }
                destinationTableCells += tableCells;
                double fallbackWidth = TableAxisExtent(table.ColumnCount, table.ColumnWidthPoints,
                    table.DefaultColumnWidthPoints, null, Math.Max(144d, 72d * table.ColumnCount));
                double fallbackHeight = TableAxisExtent(table.RowCount, table.RowHeightPoints,
                    table.DefaultRowHeightPoints, null, Math.Max(36d, 24d * table.RowCount));
                double projectedWidth = table.Geometry?.WidthPoints ?? fallbackWidth;
                double projectedHeight = table.Geometry?.HeightPoints ?? fallbackHeight;
                if (!FitsPositiveMeasurement(projectedWidth, MaximumPointMeasurement)
                    || !FitsPositiveMeasurement(projectedHeight, MaximumPointMeasurement)
                    || table.ColumnWidthPoints.Count > 0 && !FitsPositiveMeasurement(
                        AxisSourceTotal(table.ColumnCount, table.ColumnWidthPoints, table.DefaultColumnWidthPoints, projectedWidth), double.MaxValue)
                    || table.RowHeightPoints.Count > 0 && !FitsPositiveMeasurement(
                        AxisSourceTotal(table.RowCount, table.RowHeightPoints, table.DefaultRowHeightPoints, projectedHeight), double.MaxValue)) {
                    return $"Keynote table '{table.Name}' has sizing outside the PPTX measurement range.";
                }
                if (table.Geometry is { } geometry
                    && (geometry.WidthPoints <= 0 || geometry.HeightPoints <= 0)) {
                    return $"Keynote table '{table.Name}' has a zero-sized extent that cannot be represented by the PPTX table owner.";
                }
            }
        }
        return null;
    }

    private static bool FitsPositiveMeasurement(double value, double maximum, bool allowZero = false) =>
        !double.IsNaN(value) && !double.IsInfinity(value)
        && (allowZero ? value >= 0 : value > 0) && value <= maximum;

    private static bool FitsPresentationSlideMeasurement(double value) =>
        !double.IsNaN(value) && !double.IsInfinity(value)
        && value >= 914400d / 12700d
        && value <= 51206400d / 12700d;

    private static IReadOnlyList<IWorkDiagnostic> FindPowerPointProjectionDiagnostics(
        IWorkKeynoteProjection projection, CancellationToken cancellationToken) {
        bool requiresEmuRounding = projection.SlideSize is { } slideSize
                && (!IsExactEmu(slideSize.WidthPoints) || !IsExactEmu(slideSize.HeightPoints))
            || projection.Slides.SelectMany(slide => slide.TextBoxes
                    .Select(textBox => textBox.Geometry)
                    .Concat(slide.TitleBox == null
                        ? Array.Empty<IWorkGeometry?>()
                        : new[] { slide.TitleBox.Geometry })
                    .Concat(slide.Images.Select(image => image.Geometry))
                    .Concat(slide.Tables.Select(table => table.Geometry)))
                .Where(geometry => geometry != null)
                .Cast<IWorkGeometry>()
                .Any(geometry => !IsExactEmu(geometry.LeftPoints)
                    || !IsExactEmu(geometry.TopPoints)
                    || !IsExactEmu(geometry.WidthPoints)
                    || !IsExactEmu(geometry.HeightPoints))
            || projection.Slides.SelectMany(slide => slide.Tables)
                .Any(table => TableSizingRequiresEmuRounding(table))
            || projection.Slides.SelectMany(slide => slide.Tables).SelectMany(table => TableBorderWidths(table, cancellationToken)).Any(width => !IsExactEmu(width))
            || projection.Slides.SelectMany(slide => slide.Tables).SelectMany(table => table.CellPaddings)
                .Any(padding => PaddingPoints(padding).Any(points => !IsExactEmu(points)))
            || projection.Slides.SelectMany(slide => slide.TextBoxes.Concat(slide.TitleBox == null
                    ? Array.Empty<IWorkTextBox>() : new[] { slide.TitleBox }))
                .Any(box => box.Layout != null && new[] { box.Layout.LeftInsetPoints,
                    box.Layout.TopInsetPoints, box.Layout.RightInsetPoints, box.Layout.BottomInsetPoints }
                    .Any(points => points.HasValue && !IsExactEmu(points.Value)));
        var diagnostics = new List<IWorkDiagnostic>();
        if (projection.Slides.SelectMany(slide => slide.TextBoxes).Any(box => box.AutoHeightAnchor != null)) {
            diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                "IWORK_KEYNOTE_AUTO_HEIGHT_APPROXIMATED",
                "PowerPoint text layout estimates the height of Keynote text boxes. Their source center and width are retained.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation));
        }
        if (projection.Slides.SelectMany(slide => slide.TextBoxes.Select(box => box.Content)
                .Concat(slide.TitleBox == null ? Array.Empty<IWorkTextContent>() : new[] { slide.TitleBox.Content })
                .Append(slide.PresenterNoteContent))
            .SelectMany(content => global::OfficeIMO.IWork.Internal.IWorkDecimalTabLayout.Symbols(content, cancellationToken: cancellationToken))
            .Concat(projection.Slides.SelectMany(slide => slide.Tables).SelectMany(table => global::OfficeIMO.IWork.Internal.IWorkDecimalTabLayout.Symbols(table, cancellationToken)))
            .Any(symbol => symbol != null)) {
            diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning, "IWORK_KEYNOTE_DECIMAL_TAB_SYMBOL_OMITTED",
                "PPTX retains decimal tab stops but cannot explicitly preserve their source separator through the current owner; the iWork projection retains it.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Omission));
        }
        if (projection.Slides.SelectMany(slide => slide.Tables)
            .Any(table => table.ResolveMergedBorders(cancellationToken).Any(merge => !merge.IsUniform))) {
            diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                "IWORK_KEYNOTE_MERGED_TABLE_BORDERS_APPROXIMATED",
                "Merged PPTX cells use the first recovered segment of each outer edge; varying native perimeter segments remain on the source projection.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation));
        }
        if (projection.Slides.SelectMany(SlideText).SelectMany(content => content.Paragraphs)
                .SelectMany(paragraph => paragraph.Runs.Select(run => run.Style).Prepend(paragraph.Style.TextStyle))
                .Concat(projection.Slides.SelectMany(slide => slide.Tables).SelectMany(TableParagraphStyles).Select(style => style.TextStyle))
                .Any(CharacterTrackingNeedsRounding)) {
            diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                "IWORK_KEYNOTE_CHARACTER_SPACING_PRECISION",
                "Keynote character spacing was rounded to the nearest PPTX hundredth of a point; font-relative tracking remains on the source projection.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation));
        }
        if (projection.Slides.SelectMany(slide => slide.Tables).Any(table => table.Cells.Any(cell => cell.Comment != null))) {
            diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning, "IWORK_KEYNOTE_TABLE_COMMENTS_OMITTED",
                "PPTX table reconstruction omits native cell comments; qualified comments remain on the iWork projection.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Omission));
        }
        if (projection.Slides.SelectMany(slide => slide.Tables).Any(table => table.HiddenRows.Count > 0 || table.HiddenColumns.Count > 0)) {
            diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning, "IWORK_KEYNOTE_TABLE_VISIBILITY_OMITTED",
                "PPTX tables retain source-hidden rows and columns as visible content; their visibility is retained on the iWork projection.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Omission));
        }
        if (projection.Slides.SelectMany(slide => slide.Tables).SelectMany(TableParagraphStyles)
            .Any(style => style.PageBreakBefore == true || style.KeepWithNext == true || style.KeepLinesTogether == true)) {
            diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning, "IWORK_KEYNOTE_PARAGRAPH_PAGINATION_OMITTED",
                "PPTX retains supported text formatting but cannot represent source paragraph pagination flags; the iWork projection retains them.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Omission));
        }
        diagnostics.AddRange(IWorkNumericDisplayDiagnostics.ForTextTables(
            projection.Slides.SelectMany(slide => slide.Tables).SelectMany(table => table.Cells), "KEYNOTE", "PPTX", cancellationToken));
        if (projection.Slides.SelectMany(slide => slide.Tables).Any(table =>
            AxisSizingIsScaled(table.ColumnCount, table.ColumnWidthPoints, table.DefaultColumnWidthPoints, table.Geometry?.WidthPoints)
            || AxisSizingIsScaled(table.RowCount, table.RowHeightPoints, table.DefaultRowHeightPoints, table.Geometry?.HeightPoints))) {
            diagnostics.Add(new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                "IWORK_KEYNOTE_TABLE_SIZING_SCALED",
                "Individual Keynote table sizes were scaled proportionally to preserve the drawable extent.",
                lossKind: global::OfficeIMO.OfficeConversionLossKind.Approximation));
        }
        if (requiresEmuRounding) diagnostics.AddRange(new[] {
            new IWorkDiagnostic(OfficeDiagnosticSeverity.Warning,
                "IWORK_KEYNOTE_PPTX_PRECISION",
                "Keynote point measurements were quantized to the nearest PPTX EMU; source geometry and text-frame insets remain available on the load result.")
        });
        return diagnostics;
    }

    private static bool TableSizingRequiresEmuRounding(IWorkTable table) {
        if (table.RowCount <= 0 || table.ColumnCount <= 0) return false;
        return AxisSizingRequiresEmuRounding(table.ColumnCount, table.ColumnWidthPoints,
                table.DefaultColumnWidthPoints, table.Geometry?.WidthPoints,
                Math.Max(144d, 72d * table.ColumnCount))
            || AxisSizingRequiresEmuRounding(table.RowCount, table.RowHeightPoints,
                table.DefaultRowHeightPoints, table.Geometry?.HeightPoints,
                Math.Max(36d, 24d * table.RowCount));
    }

    private static bool IsExactEmu(double points) {
        double scaled = points * PowerPointUnits.EmusPerPoint;
        return scaled == Math.Round(scaled)
            && PowerPointUnits.ToPoints(PowerPointUnits.FromPoints(points)) == points;
    }

    private static double QuantizePositiveEmuPoints(double points) =>
        PowerPointUnits.ToPoints(Math.Max(1L, PowerPointUnits.FromPoints(points)));

    private static IEnumerable<IWorkTextContent> SlideText(IWorkKeynoteSlide slide) =>
        SlideTextContexts(slide).Select(item => item.Content);

    private static IEnumerable<(IWorkTextContent Content, IWorkTextBox? Frame)> SlideTextContexts(IWorkKeynoteSlide slide) {
        if (slide.TitleBox != null) yield return (slide.TitleBox.Content, slide.TitleBox);
        foreach (IWorkTextBox textBox in slide.TextBoxes) yield return (textBox.Content, textBox);
        yield return (slide.PresenterNoteContent, null);
        foreach (IWorkTable table in slide.Tables) {
            foreach (IWorkTableCell cell in table.Cells) {
                if (cell.RichText != null) yield return (cell.RichText, null);
            }
        }
    }

    private static bool FitsTextCoordinate(double? points) {
        if (!points.HasValue) return true;
        double scaled = points.Value * PowerPointUnits.EmusPerPoint;
        return FitsTextCoordinateRange(points)
            && scaled == Math.Round(scaled);
    }

    private static bool FitsTextCoordinateRange(double? points) => !points.HasValue
        || IsFinite(points.Value) && Math.Abs(points.Value) <= int.MaxValue / PowerPointUnits.EmusPerPoint;

    private static bool CanApplyListLayout(IWorkTextParagraph paragraph) {
        if (paragraph.ListLayout is not { } layout) return true;
        if (IWorkDecimalListLayout.TryResolve(paragraph, out double markerSize, out double decimalOffset)) {
            return markerSize <= 4000d
                && FitsTextCoordinate(layout.MarkerIndentPoints + decimalOffset)
                && FitsTextCoordinate(-decimalOffset);
        }
        if (paragraph.Style.TextStyle.FontSizePoints is not double fontSize || !IsFinite(fontSize)
            || fontSize <= 0 || paragraph.Runs.Any(run => run.Style.FontSizePoints is double size
                && Math.Abs(size - fontSize) > 0.00001d)) return false;
        // Additional paragraph indentation interacting with native marker geometry
        // needs an independent producer/export case before it can be reconstructed.
        if (Math.Abs(paragraph.Style.LeftIndentPoints.GetValueOrDefault()) > 0.000001d
            || Math.Abs(paragraph.Style.FirstLineIndentPoints.GetValueOrDefault()) > 0.000001d) return false;
        double offset = layout.TextIndentEm * fontSize;
        double percent = layout.MarkerScale * 100d;
        return FitsTextCoordinate(paragraph.Style.LeftIndentPoints.GetValueOrDefault() + layout.MarkerIndentPoints + offset)
            && FitsTextCoordinate(paragraph.Style.FirstLineIndentPoints.GetValueOrDefault() - offset)
            && IsFinite(percent) && percent >= 25d && percent <= 400d
            && Math.Abs(percent - Math.Round(percent)) <= 0.00001d;
    }

    private static bool FitsSpacing(double? points) => !points.HasValue
        || IsFinite(points.Value) && points.Value >= 0 && points.Value <= int.MaxValue / 100d
        && Math.Abs(points.Value - Math.Round(points.Value * 100d,
            MidpointRounding.AwayFromZero) / 100d) <= 0.00001d;

    private static bool FitsLineSpacing(double? multiplier) => !multiplier.HasValue
        || IsFinite(multiplier.Value) && multiplier.Value * 100000d >= 1d
        && multiplier.Value <= 132d
        && Math.Abs(multiplier.Value * 100000d - Math.Round(multiplier.Value * 100000d))
            <= Math.Max(1e-6d, multiplier.Value * 0.01d);

    private static bool FitsRotation(double degrees) {
        double scaled = degrees * 60000d;
        return IsFinite(degrees) && Math.Abs(degrees) <= int.MaxValue / 60000d
            && scaled == Math.Round(scaled);
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static bool IsUnsupportedHyperlink(string? value, int slideCount) {
        if (value == null) return false;
        if (!Uri.TryCreate(value, UriKind.RelativeOrAbsolute, out Uri? uri)) return true;
        return !uri.IsAbsoluteUri
            && (!PowerPointHyperlinkResolver.TryParseSlideFragment(uri, out int slideNumber)
                || slideNumber > slideCount);
    }

}
