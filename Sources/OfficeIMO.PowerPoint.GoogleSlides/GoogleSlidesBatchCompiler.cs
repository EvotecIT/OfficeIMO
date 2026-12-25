using OfficeIMO.GoogleWorkspace;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint;
using System.Globalization;

namespace OfficeIMO.PowerPoint.GoogleSlides {
    internal static class GoogleSlidesBatchCompiler {
        internal static GoogleSlidesTranslationPlan BuildPlan(PowerPointDocument presentation, GoogleSlidesSaveOptions options) =>
            Build(presentation, options, materializeRasterImages: false).Plan;

        internal static GoogleSlidesBatch Build(
            PowerPointDocument presentation,
            GoogleSlidesSaveOptions options,
            bool materializeRasterImages = true) {
            var report = new TranslationReport();
            var plan = new GoogleSlidesTranslationPlan(report) { SlideCount = presentation.Slides.Count };
            string? title = !string.IsNullOrWhiteSpace(options.Title) ? options.Title! : presentation.Properties.Title;
            if (string.IsNullOrWhiteSpace(title)) title = "Presentation";
            var batch = new GoogleSlidesBatch(title!, presentation.SlideSize.Width.ToPoints(), presentation.SlideSize.Height.ToPoints(), plan);

            for (int slideIndex = 0; slideIndex < presentation.Slides.Count; slideIndex++) {
                PowerPointSlide source = presentation.Slides[slideIndex];
                var target = new GoogleSlidesSlide(ObjectId("slide", slideIndex, 0), slideIndex) {
                    IsSkipped = source.Hidden,
                };
                PowerPointSlideBackground background = source.GetBackground();
                if (background.Kind == PowerPointSlideBackgroundKind.SolidColor) target.BackgroundColorHex = NormalizeColorHex(background.Color is { } color ? (color.A == 255 ? color.ToRgbHex() : color.ToHex()) : null);
                else if (IsSupportedSlidesBackgroundImage(background)) {
                    target.BackgroundImage = new GoogleSlidesImage(
                        ObjectId("background", slideIndex, 0),
                        0,
                        0,
                        batch.WidthPoints,
                        batch.HeightPoints,
                        background.ToBytes()!,
                        background.ImageContentType!,
                        $"background-{slideIndex + 1}{ImageExtension(background.ImageContentType)}");
                }
                if (source.Notes.TryGetExistingText(out string notes)) { target.SpeakerNotes = notes; plan.SpeakerNotesCount++; }

                int comments = source.CommentCount;
                if (comments > 0) {
                    report.Add(OfficeDiagnosticSeverity.Warning, "Comments", $"Slide {slideIndex + 1} has {comments} review comment(s), which are not exported.",
                        path: $"slide/{slideIndex + 1}/comments", code: "SLIDES.COMMENTS.SKIPPED", action: TranslationAction.Skip, count: comments);
                }

                PowerPointShape[] visibleShapes = source.ShownTopLevelShapes.Where(shape => !shape.Hidden).ToArray();
                PowerPointShape[] unsupported = visibleShapes.Where(IsUnsupported).ToArray();
                bool unsupportedBackground = IsUnsupportedBackground(background);
                int unsupportedFeatureCount = unsupported.Length + (unsupportedBackground ? 1 : 0);
                if (unsupportedFeatureCount > 0 && options.ComplexSlides == GoogleSlidesComplexSlideMode.RasterizeComplexSlides) {
                    target.IsRasterized = true;
                    target.BackgroundColorHex = null;
                    target.BackgroundImage = null;
                    if (materializeRasterImages) {
                        byte[] bytes = source.ToImage(new PowerPointImageExportOptions()).Bytes;
                        target.Add(new GoogleSlidesImage(ObjectId("render", slideIndex, 0), 0, 0, batch.WidthPoints, batch.HeightPoints, bytes, "image/png", $"slide-{slideIndex + 1}.png"));
                    }
                    plan.RasterizedSlideCount++;
                    plan.UnsupportedElementCount += unsupportedFeatureCount;
                    string rasterMessage = materializeRasterImages
                        ? $"Slide {slideIndex + 1} contains {unsupportedFeatureCount} feature(s) without a dependable native Slides equivalent and was rendered to PNG."
                        : $"Slide {slideIndex + 1} contains {unsupportedFeatureCount} feature(s) without a dependable native Slides equivalent and will be rendered to PNG during export.";
                    report.Add(OfficeDiagnosticSeverity.Warning, "ComplexSlides", rasterMessage,
                        path: $"slide/{slideIndex + 1}", code: "SLIDES.COMPLEX_SLIDE.RASTERIZED", action: TranslationAction.Rasterize, count: unsupportedFeatureCount);
                    batch.Add(target);
                    continue;
                }

                if (unsupportedBackground) {
                    plan.UnsupportedElementCount++;
                    report.Add(
                        OfficeDiagnosticSeverity.Warning,
                        "Backgrounds",
                        UnsupportedBackgroundMessage(background),
                        path: $"slide/{slideIndex + 1}/background",
                        code: "SLIDES.BACKGROUND.SKIPPED",
                        action: TranslationAction.Skip);
                }

                int inheritedText = source.EnumerateShownInheritedShapes()
                    .Count(shape => (shape is PowerPointTextBox box ? box.Paragraphs
                            : shape is PowerPointTable table ? table.Rows.SelectMany(row => row.Cells).SelectMany(cell => cell.Paragraphs)
                            : Enumerable.Empty<PowerPointParagraph>())
                        .Any(paragraph => paragraph.ShownInlineNodes.Any(node => !string.IsNullOrWhiteSpace(node.Text))));
                if (inheritedText > 0) {
                    report.Add(OfficeDiagnosticSeverity.Warning, "Layouts", $"Slide {slideIndex + 1} shows {inheritedText} text box(es) or table(s) of its layout or master, which are not exported.",
                        path: $"slide/{slideIndex + 1}/layout", code: "SLIDES.LAYOUT_TEXT.SKIPPED", action: TranslationAction.Skip, count: inheritedText);
                }

                int elementIndex = 0;
                foreach (PowerPointShape shape in visibleShapes) {
                    string id = ObjectId("element", slideIndex, elementIndex++);
                    switch (shape) {
                        case PowerPointTextBox textBox:
                            var text = PreserveTransform(new GoogleSlidesTextBox(id, shape.Left.ToPoints(), shape.Top.ToPoints(), shape.Width.ToPoints(), shape.Height.ToPoints(), BuildTextContent(textBox)), shape);
                            if (!textBox.UsesTextBoxGeometry && TryMapShape(textBox.ShapeType, out string textShapeType)) text.ShapeType = textShapeType;
                            PreserveShapeStyle(text.Style, shape);
                            PopulateTextRuns(text, textBox);
                            GoogleSlidesTextStyleRun? firstRun = text.TextRuns.FirstOrDefault();
                            if (firstRun != null) {
                                text.Bold = firstRun.Bold; text.Italic = firstRun.Italic; text.Underline = firstRun.Underline;
                                text.Strikethrough = firstRun.Strikethrough;
                                text.SmallCaps = firstRun.SmallCaps;
                                text.BaselineOffset = firstRun.BaselineOffset;
                                text.FontSize = firstRun.FontSize; text.FontFamily = firstRun.FontFamily; text.ForegroundColorHex = firstRun.ForegroundColorHex;
                                text.Hyperlink = firstRun.Hyperlink;
                            }
                            target.Add(text); plan.NativeTextBoxCount++;
                            break;
                        case PowerPointTable table when !HasMergedCells(table):
                            IReadOnlyList<IReadOnlyList<GoogleSlidesTableCell>> cells = table.Rows
                                .Select((row, rowIndex) => (IReadOnlyList<GoogleSlidesTableCell>)row.Cells
                                    .Select((cell, columnIndex) => BuildTableCell(table, cell, rowIndex, columnIndex))
                                    .ToArray()).ToArray();
                            target.Add(PreserveTransform(new GoogleSlidesTable(id, shape.Left.ToPoints(), shape.Top.ToPoints(), shape.Width.ToPoints(), shape.Height.ToPoints(), cells), shape));
                            plan.NativeTableCount++;
                            break;
                        case PowerPointImage picture when IsSupportedSlidesImage(picture):
                            target.Add(PreserveTransform(new GoogleSlidesImage(id, shape.Left.ToPoints(), shape.Top.ToPoints(), shape.Width.ToPoints(), shape.Height.ToPoints(),
                                picture.ToBytes(), picture.ContentType ?? "image/png", $"picture-{slideIndex + 1}-{elementIndex}{ImageExtension(picture.ContentType)}"), shape));
                            plan.NativeImageCount++;
                            break;
                        case PowerPointImage picture when HasImageCrop(picture):
                            plan.UnsupportedElementCount++;
                            report.Add(
                                OfficeDiagnosticSeverity.Warning,
                                "Images",
                                $"Skipped cropped image '{picture.Name ?? id}' because Google Slides exposes image crop properties as read-only. Use RasterizeComplexSlides to preserve its rendered appearance.",
                                path: $"slide/{slideIndex + 1}/{picture.Name ?? id}",
                                code: "SLIDES.IMAGE.CROP_SKIPPED",
                                action: TranslationAction.Skip);
                            break;
                        case PowerPointImage picture:
                            plan.UnsupportedElementCount++;
                            report.Add(
                                OfficeDiagnosticSeverity.Warning,
                                "Images",
                                $"Skipped image '{picture.Name ?? id}' with content type '{picture.ContentType ?? "unknown"}' because Google Slides createImage accepts PNG, JPEG, or GIF only.",
                                path: $"slide/{slideIndex + 1}/{picture.Name ?? id}",
                                code: "SLIDES.IMAGE.FORMAT_SKIPPED",
                                action: TranslationAction.Skip);
                            break;
                        case PowerPointAutoShape autoShape when TryMapShape(autoShape, out string slidesShapeType):
                            GoogleSlidesShape slidesShape = PreserveTransform(new GoogleSlidesShape(id, shape.Left.ToPoints(), shape.Top.ToPoints(), shape.Width.ToPoints(), shape.Height.ToPoints(), slidesShapeType), shape);
                            PreserveShapeStyle(slidesShape.Style, shape);
                            target.Add(slidesShape);
                            plan.NativeShapeCount++;
                            break;
                        default:
                            plan.UnsupportedElementCount++;
                            report.Add(OfficeDiagnosticSeverity.Warning, "PageElements", $"Skipped {shape.ShapeContentType} element '{shape.Name ?? id}' because PreferNativeAndReport was selected.",
                                path: $"slide/{slideIndex + 1}/{shape.Name ?? id}", code: "SLIDES.PAGE_ELEMENT.SKIPPED", action: TranslationAction.Skip);
                            break;
                    }
                }
                batch.Add(target);
            }
            if (presentation.Slides.Count == 0) report.Add(OfficeDiagnosticSeverity.Warning, "Slides", "The source presentation contains no slides.", code: "SLIDES.EMPTY_SOURCE", action: TranslationAction.Skip);
            return batch;
        }

        private static string BuildTextContent(PowerPointTextBox textBox) =>
            BuildTextContent(textBox.Paragraphs, textBox.TextListStyleElement, textBox.TextMasterStyleElement);

        private static string BuildTextContent(
            IReadOnlyList<PowerPointParagraph> paragraphs,
            OfficeXmlNode listStyle,
            OfficeXmlNode masterTextStyle,
            IReadOnlyList<OfficeXmlNode>? tableTextStyles = null) => string.Join(
                "\n",
                paragraphs.Select(paragraph => string.Concat(paragraph.ShownInlineNodes.Select(node =>
                    GetGoogleInlineText(node, paragraph, listStyle, masterTextStyle, tableTextStyles)))));

        private static void PopulateTextRuns(GoogleSlidesTextBox target, PowerPointTextBox source) {
            PopulateTextRuns(target.TextRuns, source.Paragraphs, source.TextListStyleElement, source.TextMasterStyleElement);
        }

        private static GoogleSlidesTableCell BuildTableCell(
            PowerPointTable table,
            PowerPointTableCell cell,
            int row,
            int column) {
            var textRuns = new List<GoogleSlidesTextStyleRun>();
            IReadOnlyList<OfficeXmlNode> tableTextStyles =
                PowerPointSlideImageRenderer.ResolveTableCellTextStyleElements(table, row, column);
            PopulateTextRuns(textRuns, cell.Paragraphs, cell.TextListStyleElement, cell.TextMasterStyleElement, tableTextStyles);
            return new GoogleSlidesTableCell(
                BuildTextContent(cell.Paragraphs, cell.TextListStyleElement, cell.TextMasterStyleElement, tableTextStyles), textRuns);
        }

        private static void PopulateTextRuns(
            ICollection<GoogleSlidesTextStyleRun> target,
            IReadOnlyList<PowerPointParagraph> paragraphs,
            OfficeXmlNode listStyle,
            OfficeXmlNode masterTextStyle,
            IReadOnlyList<OfficeXmlNode>? tableTextStyles = null) {
            int offset = 0;
            for (int paragraphIndex = 0; paragraphIndex < paragraphs.Count; paragraphIndex++) {
                PowerPointParagraph paragraph = paragraphs[paragraphIndex];
                foreach (PowerPointParagraphInline node in paragraph.ShownInlineNodes) {
                    if (node.Kind == PowerPointParagraphInlineKind.LineBreak) {
                        offset++;
                        continue;
                    }
                    PowerPointTextRun? run = node.Run;
                    IReadOnlyList<PowerPointEffectiveTextSegment> segments = run == null
                        ? new[] { new PowerPointEffectiveTextSegment(node.Text, PowerPointEffectiveRunStyleResolver.ResolveEquation(
                            paragraph, listStyle, masterTextStyle, tableTextStyles)) }
                        : PowerPointEffectiveRunStyleResolver.ResolveSegments(run, paragraph, listStyle, masterTextStyle, tableTextStyles);
                    foreach (PowerPointEffectiveTextSegment segment in segments) {
                        EffectiveGoogleRunStyle effective = ToGoogleRunStyle(segment.Style);
                        string text = GetGoogleText(segment.Text, effective);
                        int endIndex = offset + text.Length;
                        if (endIndex <= offset) continue;
                        target.Add(new GoogleSlidesTextStyleRun {
                            StartIndex = offset,
                            EndIndex = endIndex,
                            Bold = effective.Bold ?? false,
                            Italic = effective.Italic ?? false,
                            Underline = effective.Underline ?? false,
                            Strikethrough = effective.Strikethrough ?? false,
                            SmallCaps = effective.Capitalization == OfficeCapitalization.SmallCaps,
                            BaselineOffset = ToGoogleBaselineOffset(effective.BaselinePercent),
                            FontSize = effective.FontSizePoints.HasValue
                                ? (int?)Math.Round(effective.FontSizePoints.Value, MidpointRounding.AwayFromZero)
                                : null,
                            FontFamily = effective.FontName,
                            ForegroundColorHex = NormalizeColorHex(effective.Color),
                            Hyperlink = ToGoogleHyperlink(run?.Hyperlink),
                        });
                        offset = endIndex;
                    }
                }
                if (paragraphIndex + 1 < paragraphs.Count) offset++;
            }
        }

        internal static string GetGoogleInlineText(
            PowerPointParagraphInline node,
            PowerPointParagraph paragraph,
            OfficeXmlNode listStyle,
            OfficeXmlNode masterTextStyle,
            IReadOnlyList<OfficeXmlNode>? tableTextStyles = null) {
            if (node.Kind == PowerPointParagraphInlineKind.LineBreak) return "\n";
            if (node.Run == null) return node.Text;
            return GetGoogleText(node.Run, ResolveEffectiveRunStyle(node.Run, paragraph, listStyle, masterTextStyle, tableTextStyles));
        }

        internal static string? ToGoogleHyperlink(Uri? hyperlink) {
            if (hyperlink == null) return null;
            if (hyperlink.IsAbsoluteUri) return hyperlink.AbsoluteUri;
            string value = hyperlink.OriginalString;
            if (!value.StartsWith("#slide-", StringComparison.OrdinalIgnoreCase)
                || !int.TryParse(value.Substring(7), NumberStyles.None, CultureInfo.InvariantCulture, out int slideNumber)
                || slideNumber < 1) {
                return null;
            }
            return "#slide-" + slideNumber.ToString(CultureInfo.InvariantCulture);
        }

        internal static string GetSlideObjectId(int slideNumber) =>
            ObjectId("slide", slideNumber - 1, 0);

        internal static string GetGoogleText(PowerPointTextRun run) {
            string text = run.Text ?? string.Empty;
            if (run.Capitalization != OfficeCapitalization.AllCaps) return text;
            return text.ToUpper(ResolveRunCulture(run.Language));
        }

        internal static string GetGoogleText(
            PowerPointTextRun run,
            PowerPointParagraph paragraph,
            OfficeXmlNode listStyle,
            OfficeXmlNode masterTextStyle) =>
            GetGoogleText(run, ResolveEffectiveRunStyle(run, paragraph, listStyle, masterTextStyle));

        internal static bool IsGoogleSmallCaps(
            PowerPointTextRun run,
            PowerPointParagraph paragraph,
            OfficeXmlNode listStyle,
            OfficeXmlNode masterTextStyle) =>
            ResolveEffectiveRunStyle(run, paragraph, listStyle, masterTextStyle).Capitalization == OfficeCapitalization.SmallCaps;

        internal static string? GetGoogleBaselineOffset(
            PowerPointTextRun run,
            PowerPointParagraph paragraph,
            OfficeXmlNode listStyle,
            OfficeXmlNode masterTextStyle) =>
            ToGoogleBaselineOffset(ResolveEffectiveRunStyle(run, paragraph, listStyle, masterTextStyle).BaselinePercent);

        private static string GetGoogleText(PowerPointTextRun run, EffectiveGoogleRunStyle effective) =>
            GetGoogleText(run.Text ?? string.Empty, effective);

        private static string GetGoogleText(string text, EffectiveGoogleRunStyle effective) {
            if (effective.Capitalization != OfficeCapitalization.AllCaps) return text;
            return text.ToUpper(ResolveRunCulture(effective.Language));
        }

        internal static EffectiveGoogleRunStyle ResolveEffectiveRunStyle(
            PowerPointTextRun run,
            PowerPointParagraph paragraph,
            OfficeXmlNode listStyle,
            OfficeXmlNode masterTextStyle,
            IReadOnlyList<OfficeXmlNode>? tableTextStyles = null) {
            PowerPointEffectiveRunStyle effective = PowerPointEffectiveRunStyleResolver.Resolve(
                run, paragraph, listStyle, masterTextStyle,
                tableTextStyles);
            return ToGoogleRunStyle(effective);
        }

        internal static EffectiveGoogleRunStyle ToGoogleRunStyle(PowerPointEffectiveRunStyle effective) {
            return new EffectiveGoogleRunStyle(
                effective.Capitalization,
                effective.BaselinePercent,
                effective.Language,
                effective.FontSizePoints,
                effective.FontName,
                effective.Color,
                effective.Bold,
                effective.Italic,
                effective.UnderlineStyle.HasValue
                    ? effective.UnderlineStyle.Value != PowerPointUnderlineStyle.None
                    : (bool?)null,
                effective.StrikeStyle.HasValue
                    ? effective.StrikeStyle.Value != OfficeTextDecorationStyle.None
                    : (bool?)null);
        }

        internal readonly struct EffectiveGoogleRunStyle {
            internal EffectiveGoogleRunStyle(
                OfficeCapitalization? capitalization,
                double? baselinePercent,
                string? language,
                double? fontSizePoints,
                string? fontName,
                string? color,
                bool? bold,
                bool? italic,
                bool? underline,
                bool? strikethrough) {
                Capitalization = capitalization;
                BaselinePercent = baselinePercent;
                Language = language;
                FontSizePoints = fontSizePoints;
                FontName = fontName;
                Color = color;
                Bold = bold;
                Italic = italic;
                Underline = underline;
                Strikethrough = strikethrough;
            }

            internal OfficeCapitalization? Capitalization { get; }
            internal double? BaselinePercent { get; }
            internal string? Language { get; }
            internal double? FontSizePoints { get; }
            internal string? FontName { get; }
            internal string? Color { get; }
            internal bool? Bold { get; }
            internal bool? Italic { get; }
            internal bool? Underline { get; }
            internal bool? Strikethrough { get; }
        }

        private static CultureInfo ResolveRunCulture(string? language) {
            if (string.IsNullOrWhiteSpace(language)) return CultureInfo.InvariantCulture;
            try {
                return CultureInfo.GetCultureInfo(language);
            } catch (CultureNotFoundException) {
                return CultureInfo.InvariantCulture;
            }
        }

        internal static string? ToGoogleBaselineOffset(double? baselinePercent) => baselinePercent switch {
            > 0 => "SUPERSCRIPT",
            < 0 => "SUBSCRIPT",
            _ => null,
        };

        private static bool IsUnsupported(PowerPointShape shape) => (shape is PowerPointImage picture && (!IsSupportedSlidesImage(picture) || HasImageCrop(picture)))
            || (shape is PowerPointAutoShape autoShape && !TryMapShape(autoShape, out _))
            || (shape is PowerPointTable table && HasMergedCells(table))
            || shape.ShapeContentType == PowerPointShapeContentType.Chart
            || shape.ShapeContentType == PowerPointShapeContentType.SmartArt
            || shape.ShapeContentType == PowerPointShapeContentType.Media
            || shape.ShapeContentType == PowerPointShapeContentType.Group
            || shape.ShapeContentType == PowerPointShapeContentType.Connector
            || shape.ShapeContentType == PowerPointShapeContentType.OleObject
            || shape.ShapeContentType == PowerPointShapeContentType.Unknown;

        private static bool IsSupportedSlidesImage(PowerPointImage picture) {
            return IsSupportedSlidesImageContentType(picture.ContentType) && !HasImageCrop(picture);
        }

        private static bool HasImageCrop(PowerPointImage picture) =>
            Math.Abs(picture.Crop.Left) > double.Epsilon
            || Math.Abs(picture.Crop.Top) > double.Epsilon
            || Math.Abs(picture.Crop.Right) > double.Epsilon
            || Math.Abs(picture.Crop.Bottom) > double.Epsilon;

        private static bool IsSupportedSlidesImageContentType(string? imageContentType) {
            string contentType = imageContentType ?? string.Empty;
            return contentType.Equals("image/png", StringComparison.OrdinalIgnoreCase)
                || contentType.Equals("image/jpeg", StringComparison.OrdinalIgnoreCase)
                || contentType.Equals("image/jpg", StringComparison.OrdinalIgnoreCase)
                || contentType.Equals("image/gif", StringComparison.OrdinalIgnoreCase);
        }

        private static T PreserveTransform<T>(T element, PowerPointShape source) where T : GoogleSlidesElement {
            element.RotationDegrees = source.Rotation ?? 0d;
            element.HorizontalFlip = source.HorizontalFlip == true;
            element.VerticalFlip = source.VerticalFlip == true;
            return element;
        }

        private static void PreserveShapeStyle(GoogleSlidesShapeStyle target, PowerPointShape source) {
            OfficeColor? fill = source.ResolveFillColorForExport();
            target.FillColorHex = fill?.ToRgbHex();
            target.FillTransparencyPercent = (source.FillOpacity is double opacity ? (int?)Math.Round((1d - opacity) * 100d) : null)
                ?? (fill.HasValue && fill.Value.A < byte.MaxValue
                    ? (int?)Math.Round((1d - fill.Value.A / 255d) * 100d) : null);
            target.OutlineColorHex = source.ResolveOutlineColorForExport()?.ToRgbHex();
            target.OutlineWidthPoints = source.StrokeWidth?.ToPoints();
        }

        private static bool IsSupportedSlidesBackgroundImage(PowerPointSlideBackground background) =>
            background.Kind == PowerPointSlideBackgroundKind.Image
            && background.ToBytes() is { Length: > 0 }
            && !background.ImageCrop.HasCrop
            && IsSupportedSlidesImageContentType(background.ImageContentType);

        private static bool IsUnsupportedBackground(PowerPointSlideBackground background) =>
            (background.Kind == PowerPointSlideBackgroundKind.Image && !IsSupportedSlidesBackgroundImage(background))
            || background.Kind == PowerPointSlideBackgroundKind.LinearGradient
            || background.Kind == PowerPointSlideBackgroundKind.Unsupported;

        private static string UnsupportedBackgroundMessage(PowerPointSlideBackground background) => background.Kind switch {
            PowerPointSlideBackgroundKind.Image when background.ImageCrop.HasCrop => "Skipped the cropped slide image background because Google Slides stretched-picture backgrounds cannot preserve PowerPoint source cropping.",
            PowerPointSlideBackgroundKind.Image => $"Skipped the slide image background with content type '{background.ImageContentType ?? "unknown"}' because Google Slides stretched-picture backgrounds accept PNG, JPEG, or GIF content.",
            PowerPointSlideBackgroundKind.LinearGradient => "Skipped the slide gradient background because Google Slides page backgrounds support solid fills but not PowerPoint gradient fills.",
            _ => $"Skipped the slide background because it has no dependable native Google Slides equivalent{(string.IsNullOrWhiteSpace(background.UnsupportedReason) ? "." : $": {background.UnsupportedReason}")}",
        };

        private static string ImageExtension(string? contentType) => (contentType ?? string.Empty).ToLowerInvariant() switch {
            "image/jpeg" or "image/jpg" => ".jpg",
            "image/gif" => ".gif",
            _ => ".png",
        };

        internal static string? NormalizeColorHex(string? value) {
            if (string.IsNullOrWhiteSpace(value)) return null;
            string candidate = value!.Trim().TrimStart('#');
            if (candidate.Length >= 6) candidate = candidate.Substring(candidate.Length - 6);
            if (candidate.Length != 6) return null;
            for (int index = 0; index < candidate.Length; index++) {
                char character = candidate[index];
                if (!((character >= '0' && character <= '9')
                    || (character >= 'a' && character <= 'f')
                    || (character >= 'A' && character <= 'F'))) {
                    return null;
                }
            }
            return candidate.ToUpperInvariant();
        }

        private static bool HasMergedCells(PowerPointTable table) {
            return table.Rows.SelectMany(row => row.Cells).Any(cell => cell.IsMergedCell || cell.IsMergeAnchor);
        }

        private static bool TryMapShape(PowerPointAutoShape shape, out string slidesShapeType) =>
            TryMapShape(shape.ShapeType, out slidesShapeType);

        private static bool TryMapShape(OfficePresetShapeType? shapeType, out string slidesShapeType) {
            if (shapeType == OfficePresetShapeType.Rectangle) slidesShapeType = "RECTANGLE";
            else if (shapeType == OfficePresetShapeType.RoundRectangle) slidesShapeType = "ROUND_RECTANGLE";
            else if (shapeType == OfficePresetShapeType.Ellipse) slidesShapeType = "ELLIPSE";
            else if (shapeType == OfficePresetShapeType.Triangle) slidesShapeType = "TRIANGLE";
            else if (shapeType == OfficePresetShapeType.RightTriangle) slidesShapeType = "RIGHT_TRIANGLE";
            else if (shapeType == OfficePresetShapeType.Parallelogram) slidesShapeType = "PARALLELOGRAM";
            else if (shapeType == OfficePresetShapeType.Trapezoid) slidesShapeType = "TRAPEZOID";
            else if (shapeType == OfficePresetShapeType.Diamond) slidesShapeType = "DIAMOND";
            else if (shapeType == OfficePresetShapeType.RightArrow) slidesShapeType = "RIGHT_ARROW";
            else {
                slidesShapeType = string.Empty;
                return false;
            }

            return true;
        }

        private static string ObjectId(string kind, int slideIndex, int elementIndex) => $"officeimo_{kind}_{slideIndex + 1:D4}_{elementIndex + 1:D4}";
    }
}
