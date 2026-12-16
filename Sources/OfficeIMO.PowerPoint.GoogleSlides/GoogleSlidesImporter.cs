using OfficeIMO.GoogleWorkspace;
using OfficeIMO.GoogleWorkspace.Drive;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;

namespace OfficeIMO.PowerPoint.GoogleSlides {
    /// <summary>Imports Google presentations through Drive-exported PPTX or native Slides projection.</summary>
    public sealed class GoogleSlidesImporter : IGoogleSlidesImporter {
        /// <summary>Loads a Google presentation and returns a caller-owned OfficeIMO presentation with source metadata.</summary>
        /// <remarks>Drive export is the default mode. Native mode projects supported Slides objects and records fidelity notices for unsupported content.</remarks>
        public async Task<GoogleSlidesImportResult> ImportAsync(string presentationId, GoogleWorkspaceSession session, GoogleSlidesImportOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(presentationId);
            ArgumentNullException.ThrowIfNull(session);
            GoogleSlidesImportOptions effective = options ?? new GoogleSlidesImportOptions();
            if (effective.MaxImageBytes <= 0) {
                throw new ArgumentOutOfRangeException(nameof(options),
                    "MaxImageBytes must be greater than zero.");
            }
            return effective.Mode == GoogleWorkspaceImportMode.DriveExport
                ? await ImportDriveAsync(presentationId, session, effective, cancellationToken).ConfigureAwait(false)
                : await ImportNativeAsync(presentationId, session, effective,
                    cancellationToken).ConfigureAwait(false);
        }

        private static async Task<GoogleSlidesImportResult> ImportDriveAsync(string id, GoogleWorkspaceSession session, GoogleSlidesImportOptions options, CancellationToken cancellationToken) {
            var report = new TranslationReport();
            using var drive = new GoogleDriveClient(session);
            GoogleDriveFile source = await drive.GetFileAsync(id, report: report, cancellationToken: cancellationToken).ConfigureAwait(false);
            EnsurePresentation(source, id);
            EnsureDownloadable(source, id);
            byte[] bytes = await drive.ExportAsync(id, GoogleDriveMimeTypes.MicrosoftPowerPoint, options.Progress, report, cancellationToken: cancellationToken).ConfigureAwait(false);
            var stream = new MemoryStream(bytes, writable: true);
            PowerPointDocument presentation;
            try { presentation = PowerPointDocument.Load(stream, options.LoadOptions); } catch { stream.Dispose(); throw; }
            report.Add(OfficeDiagnosticSeverity.Information, "DriveExportImport", "The Google presentation was exported to PPTX through Drive and loaded by OfficeIMO.", code: "SLIDES.IMPORT.DRIVE_EXPORT", action: TranslationAction.Preserve);
            return new GoogleSlidesImportResult(presentation, Reference(source, id, report), report);
        }

        private static async Task<GoogleSlidesImportResult> ImportNativeAsync(string id,
            GoogleWorkspaceSession session, GoogleSlidesImportOptions options,
            CancellationToken cancellationToken) {
            var report = new TranslationReport();
            using var drive = new GoogleDriveClient(session);
            GoogleDriveFile source = await drive.GetFileAsync(id, report: report, cancellationToken: cancellationToken).ConfigureAwait(false);
            EnsurePresentation(source, id);
            EnsureDownloadable(source, id);
            GoogleWorkspaceAccessToken token = await session.AcquireAccessTokenAsync(new[] { GoogleWorkspaceScopeCatalog.PresentationsReadonly }, cancellationToken).ConfigureAwait(false);
            using var transport = new GoogleWorkspaceHttpTransport(session);
            GoogleSlidesApiPresentationResponse response = await transport.SendJsonAsync<GoogleSlidesApiPresentationResponse>(token.AccessToken, HttpMethod.Get,
                $"https://slides.googleapis.com/v1/presentations/{Uri.EscapeDataString(id)}", null, GoogleWorkspaceRequestSafety.Safe, "Google Slides API", report,
                GoogleSlidesJsonSerializerContext.Default.GoogleSlidesApiPresentationResponse, cancellationToken: cancellationToken).ConfigureAwait(false);
            PowerPointDocument presentation = await ProjectAsync(response,
                transport, token.AccessToken, options, report,
                cancellationToken).ConfigureAwait(false);
            report.Add(OfficeDiagnosticSeverity.Information, "NativeImport", "Slides, text boxes, core text styles, tables, images, geometry, and speaker-note text were projected into OfficeIMO.", code: "SLIDES.IMPORT.NATIVE", action: TranslationAction.Preserve);
            return new GoogleSlidesImportResult(presentation, Reference(source, id, report, response), report);
        }

        private static async Task<PowerPointDocument> ProjectAsync(
            GoogleSlidesApiPresentationResponse source,
            GoogleWorkspaceHttpTransport transport,
            string token,
            GoogleSlidesImportOptions options,
            TranslationReport report,
            CancellationToken cancellationToken) {
            var stream = new MemoryStream();
            PowerPointDocument presentation = PowerPointDocument.CreateForImport(stream);
            try {
                if (source.PageSize?.Width != null && source.PageSize.Height != null) presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(ToPoints(source.PageSize.Width)),OfficeIMO.OfficeLength.Points(ToPoints(source.PageSize.Height)));
                foreach (GoogleSlidesApiPage sourceSlide in source.Slides) {
                    PowerPointSlide slide = presentation.AddSlide();
                    slide.Hidden = sourceSlide.SlideProperties?.IsSkipped == true;
                    GoogleSlidesApiRgbColor? backgroundColor = sourceSlide.PageProperties?.PageBackgroundFill?.SolidFill?.Color?.RgbColor;
                    if (backgroundColor != null) {
                        slide.BackgroundColor = OfficeColor.Parse(ToHex(backgroundColor), OfficeColorSyntax.Hex);
                    } else if (sourceSlide.PageProperties?.PageBackgroundFill?.StretchedPictureFill?.ContentUrl is string backgroundUrl
                        && !string.IsNullOrWhiteSpace(backgroundUrl)) {
                        try {
                            Uri trustedUrl = GetTrustedImageUrl(backgroundUrl);
                            byte[] bytes = await transport.SendBytesAsync(
                                token,
                                HttpMethod.Get,
                                trustedUrl.AbsoluteUri,
                                GoogleWorkspaceRequestSafety.Safe,
                                "Google Slides background image",
                                report,
                                preserveRequestUri: true,
                                includeAuthorization: false,
                                maxResponseBytes: options.MaxImageBytes,
                                cancellationToken: cancellationToken).ConfigureAwait(false);
                            using var image = new MemoryStream(bytes, writable: false);
                            slide.BackgroundImage(image, DetectImageType(bytes));
                        } catch (Exception ex) when (!(ex is OperationCanceledException)) {
                            report.Add(
                                OfficeDiagnosticSeverity.Warning,
                                "Backgrounds",
                                $"The image background on slide '{sourceSlide.ObjectId ?? "unspecified"}' could not be downloaded; Drive-export import preserves the original presentation package.",
                                code: "SLIDES.IMPORT.BACKGROUND_IMAGE_FALLBACK",
                                action: TranslationAction.Skip);
                        }
                    }
                    foreach (GoogleSlidesApiPageElement element in sourceSlide.PageElements) {
                        ElementGeometry geometry = ProjectGeometry(element, report);
                        double left = geometry.Left;
                        double top = geometry.Top;
                        double width = geometry.Width;
                        double height = geometry.Height;
                        if (element.Shape?.Text != null) {
                            string text = ExtractText(element.Shape.Text);
                            PowerPointTextBox box;
                            if (TryMapShapeType(element.Shape.ShapeType, out OfficePresetShapeType textShapeType)) {
                                box = slide.AddTextShape(textShapeType, text, OfficeIMO.OfficeLength.Points(left), OfficeIMO.OfficeLength.Points(top), OfficeIMO.OfficeLength.Points(Math.Max(1, width)), OfficeIMO.OfficeLength.Points(Math.Max(1, height)), element.ObjectId);
                            } else {
                                box = slide.AddTextBox(text,global::OfficeIMO.OfficeLength.Points(left),global::OfficeIMO.OfficeLength.Points(top),global::OfficeIMO.OfficeLength.Points(Math.Max(1, width)),global::OfficeIMO.OfficeLength.Points(Math.Max(1, height)));
                                if (!string.Equals(element.Shape.ShapeType, "TEXT_BOX", StringComparison.OrdinalIgnoreCase)) {
                                    report.Add(
                                        OfficeDiagnosticSeverity.Warning,
                                        "Shapes",
                                        $"Native Google Slides text shape '{element.Shape.ShapeType ?? "unspecified"}' was imported as a plain PowerPoint text box because its geometry is unsupported.",
                                        code: "SLIDES.IMPORT.TEXT_SHAPE_GEOMETRY_UNSUPPORTED",
                                        action: TranslationAction.Flatten);
                                }
                            }
                            ApplyTransform(box, geometry);
                            ApplyShapeStyle(box, element.Shape, report, element.ObjectId);
                            ApplyTextRuns(box, element.Shape.Text);
                        } else if (element.Shape != null) {
                            if (TryMapShapeType(element.Shape.ShapeType, out OfficePresetShapeType shapeType)) {
                                PowerPointAutoShape shape = slide.AddShape(shapeType, OfficeIMO.OfficeLength.Points(left), OfficeIMO.OfficeLength.Points(top), OfficeIMO.OfficeLength.Points(Math.Max(1, width)), OfficeIMO.OfficeLength.Points(Math.Max(1, height)), element.ObjectId);
                                ApplyTransform(shape, geometry);
                                ApplyShapeStyle(shape, element.Shape, report, element.ObjectId);
                            } else {
                                report.Add(
                                    OfficeDiagnosticSeverity.Warning,
                                    "Shapes",
                                    $"Native Google Slides shape '{element.Shape.ShapeType ?? "unspecified"}' could not be mapped to PowerPoint geometry.",
                                    code: "SLIDES.IMPORT.SHAPE_UNSUPPORTED",
                                    action: TranslationAction.Skip);
                            }
                        } else if (element.Table != null && element.Table.Rows > 0 && element.Table.Columns > 0) {
                            PowerPointTable table = slide.AddTable(element.Table.Rows,element.Table.Columns,global::OfficeIMO.OfficeLength.Points(left),global::OfficeIMO.OfficeLength.Points(top),global::OfficeIMO.OfficeLength.Points(Math.Max(1, width)),global::OfficeIMO.OfficeLength.Points(Math.Max(1, height)));
                            ApplyTransform(table, geometry);
                            for (int row = 0; row < Math.Min(table.Rows.Count, element.Table.TableRows.Count); row++) {
                                for (int column = 0; column < Math.Min(table.Rows[row].Cells.Count, element.Table.TableRows[row].TableCells.Count); column++) {
                                    GoogleSlidesApiTextContent? cellText = element.Table.TableRows[row].TableCells[column].Text;
                                    PowerPointTableCell cell = table.Rows[row].Cells[column];
                                    if (cellText != null) ApplyTextRuns(cell, cellText);
                                }
                            }
                        } else if (element.Image?.ContentUrl is string url && !string.IsNullOrWhiteSpace(url)) {
                            try {
                                Uri trustedUrl = GetTrustedImageUrl(url);
                                byte[] bytes = await transport.SendBytesAsync(
                                    token,
                                    HttpMethod.Get,
                                    trustedUrl.AbsoluteUri,
                                    GoogleWorkspaceRequestSafety.Safe,
                                    "Google Slides image",
                                    report,
                                    preserveRequestUri: true,
                                    includeAuthorization: false,
                                    maxResponseBytes: options.MaxImageBytes,
                                    cancellationToken: cancellationToken).ConfigureAwait(false);
                                using var image = new MemoryStream(bytes, writable: false);
                                PowerPointImage picture = slide.AddImage(image, DetectImageType(bytes), OfficeIMO.OfficeLength.Points(left), OfficeIMO.OfficeLength.Points(top), OfficeIMO.OfficeLength.Points(Math.Max(1, width)), OfficeIMO.OfficeLength.Points(Math.Max(1, height)));
                                ApplyTransform(picture, geometry);
                            } catch (Exception ex) when (!(ex is OperationCanceledException)) {
                                report.Add(OfficeDiagnosticSeverity.Warning, "Images", "A native Google Slides image could not be downloaded; Drive-export import remains the broad fallback.", code: "SLIDES.IMPORT.IMAGE_FALLBACK", action: TranslationAction.Skip);
                            }
                        }
                    }
                    string? notesId = sourceSlide.SlideProperties?.NotesPage?.NotesProperties?.SpeakerNotesObjectId;
                    GoogleSlidesApiPageElement? notesShape = sourceSlide.SlideProperties?.NotesPage?.PageElements.FirstOrDefault(element => string.Equals(element.ObjectId, notesId, StringComparison.Ordinal));
                    string notes = ExtractText(notesShape?.Shape?.Text);
                    if (!string.IsNullOrWhiteSpace(notes)) slide.Notes.Text = notes;
                }
                presentation.Save();
                return presentation;
            } catch { presentation.Dispose(); stream.Dispose(); throw; }
        }

        private static string ExtractText(GoogleSlidesApiTextContent? text) {
            if (text == null) return string.Empty;
            string value = string.Concat(text.TextElements.Select(element => element.TextRun?.Content));
            return value.EndsWith("\n", StringComparison.Ordinal) ? value.Substring(0, value.Length - 1) : value;
        }

        private static void ApplyTextRuns(PowerPointTextBox box, GoogleSlidesApiTextContent text) {
            IReadOnlyList<ImportedTextParagraph> sourceParagraphs = CreateImportedTextParagraphs(text);
            IReadOnlyList<PowerPointParagraph> targetParagraphs = box.SetParagraphs(sourceParagraphs.Select(paragraph => paragraph.Text));
            ApplyTextRuns(targetParagraphs, sourceParagraphs);
        }

        private static void ApplyTextRuns(PowerPointTableCell cell, GoogleSlidesApiTextContent text) {
            IReadOnlyList<ImportedTextParagraph> sourceParagraphs = CreateImportedTextParagraphs(text);
            IReadOnlyList<PowerPointParagraph> targetParagraphs = cell.SetParagraphs(sourceParagraphs.Select(paragraph => paragraph.Text));
            ApplyTextRuns(targetParagraphs, sourceParagraphs);
        }

        private static void ApplyTextRuns(
            IReadOnlyList<PowerPointParagraph> targetParagraphs,
            IReadOnlyList<ImportedTextParagraph> sourceParagraphs) {
            for (int paragraphIndex = 0; paragraphIndex < targetParagraphs.Count && paragraphIndex < sourceParagraphs.Count; paragraphIndex++) {
                PowerPointParagraph targetParagraph = targetParagraphs[paragraphIndex];
                IReadOnlyList<ImportedTextRun> sourceRuns = sourceParagraphs[paragraphIndex].Runs;
                if (sourceRuns.Count == 0) continue;

                PowerPointTextRun targetRun = targetParagraph.Runs.FirstOrDefault() ?? targetParagraph.AddText(string.Empty);
                for (int runIndex = 0; runIndex < sourceRuns.Count; runIndex++) {
                    ImportedTextRun sourceRun = sourceRuns[runIndex];
                    if (runIndex == 0) {
                        targetRun.Text = sourceRun.Text;
                    } else {
                        targetRun = targetParagraph.AddText(sourceRun.Text);
                    }
                    ApplyTextRunStyle(targetRun, sourceRun.Style);
                }
            }
        }

        private static IReadOnlyList<ImportedTextParagraph> CreateImportedTextParagraphs(GoogleSlidesApiTextContent text) {
            var paragraphs = new List<ImportedTextParagraph> { new ImportedTextParagraph() };
            ImportedTextParagraph current = paragraphs[0];
            foreach (GoogleSlidesApiTextElement element in text.TextElements) {
                if (element.ParagraphMarker != null && current.Runs.Count > 0) {
                    current = new ImportedTextParagraph();
                    paragraphs.Add(current);
                }

                GoogleSlidesApiTextRun? sourceRun = element.TextRun;
                if (sourceRun == null) continue;
                string normalized = (sourceRun.Content ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n');
                string[] parts = normalized.Split(new[] { '\n' }, StringSplitOptions.None);
                for (int partIndex = 0; partIndex < parts.Length; partIndex++) {
                    if (parts[partIndex].Length > 0) current.Runs.Add(new ImportedTextRun(parts[partIndex], sourceRun.Style));
                    if (partIndex < parts.Length - 1) {
                        current = new ImportedTextParagraph();
                        paragraphs.Add(current);
                    }
                }
            }

            // Google terminates text content with a newline. Keep intentional empty paragraphs but not the
            // extra container created solely by that final terminator.
            if (paragraphs.Count > 1 && paragraphs[paragraphs.Count - 1].Runs.Count == 0) paragraphs.RemoveAt(paragraphs.Count - 1);
            return paragraphs;
        }

        private sealed class ImportedTextParagraph {
            internal List<ImportedTextRun> Runs { get; } = new List<ImportedTextRun>();
            internal string Text => string.Concat(Runs.Select(run => run.Text));
        }

        private sealed class ImportedTextRun {
            internal ImportedTextRun(string text, GoogleSlidesApiTextStyle? style) { Text = text; Style = style; }
            internal string Text { get; }
            internal GoogleSlidesApiTextStyle? Style { get; }
        }

        private static void ApplyTextRunStyle(PowerPointTextRun run, GoogleSlidesApiTextStyle? style) {
            if (style == null) return;
            run.Bold = style.Bold == true;
            run.Italic = style.Italic == true;
            run.Underline = style.Underline == true;
            run.Strikethrough = style.Strikethrough == true;
            run.Capitalization = style.SmallCaps == true ? PowerPointCapitalization.SmallCaps : null;
            run.BaselinePercent = style.BaselineOffset switch {
                "SUPERSCRIPT" => 30D,
                "SUBSCRIPT" => -25D,
                _ => null,
            };
            if (style.FontSize != null) run.FontSize = global::OfficeIMO.OfficeLength.Points((int)Math.Round(ToPoints(style.FontSize)));
            if (!string.IsNullOrWhiteSpace(style.FontFamily)) run.FontFamily = style.FontFamily;
            if (style.ForegroundColor?.OpaqueColor?.RgbColor is GoogleSlidesApiRgbColor textColor) run.Color = OfficeIMO.OfficeColor.Parse(ToHex(textColor));
            if (Uri.TryCreate(style.Link?.Url, UriKind.Absolute, out Uri? link)) run.Hyperlink = link;
        }
        private static double ToPoints(GoogleSlidesApiDimension? dimension) => dimension == null ? 0 : ToPoints(dimension.Magnitude, dimension.Unit);
        private static double ToPoints(double value, string? unit) => string.Equals(unit, "EMU", StringComparison.OrdinalIgnoreCase) ? value / 12700d : value;
        private static ElementGeometry ProjectGeometry(GoogleSlidesApiPageElement element, TranslationReport report) {
            GoogleSlidesApiTransform? transform = element.Transform;
            double matrixScaleX = transform?.ScaleX ?? 1;
            double matrixScaleY = transform?.ScaleY ?? 1;
            double shearX = transform?.ShearX ?? 0;
            double shearY = transform?.ShearY ?? 0;
            double scaleX = Math.Sqrt((matrixScaleX * matrixScaleX) + (shearY * shearY));
            double scaleY = Math.Sqrt((shearX * shearX) + (matrixScaleY * matrixScaleY));
            double rotationRadians = scaleX > 0.000000001
                ? Math.Atan2(shearY, matrixScaleX)
                : Math.Atan2(-shearX, matrixScaleY);
            double determinant = (matrixScaleX * matrixScaleY) - (shearX * shearY);
            bool verticalFlip = determinant < 0;
            double cos = Math.Cos(rotationRadians);
            double sin = Math.Sin(rotationRadians);
            double normalizedScaleX = cos;
            double normalizedShearY = sin;
            double normalizedShearX = verticalFlip ? sin : -sin;
            double normalizedScaleY = verticalFlip ? -cos : cos;
            double tolerance = 0.0000001 * Math.Max(1, Math.Max(scaleX, scaleY));
            bool exact = scaleX > 0.000000001
                && scaleY > 0.000000001
                && Math.Abs(matrixScaleX - (normalizedScaleX * scaleX)) <= tolerance
                && Math.Abs(shearY - (normalizedShearY * scaleX)) <= tolerance
                && Math.Abs(shearX - (normalizedShearX * scaleY)) <= tolerance
                && Math.Abs(matrixScaleY - (normalizedScaleY * scaleY)) <= tolerance;

            double width = ToPoints(element.Size?.Width) * scaleX;
            double height = ToPoints(element.Size?.Height) * scaleY;
            double translateX = ToPoints(transform?.TranslateX ?? 0, transform?.Unit);
            double translateY = ToPoints(transform?.TranslateY ?? 0, transform?.Unit);
            double left = translateX + (normalizedScaleX * width / 2d) + (normalizedShearX * height / 2d) - (width / 2d);
            double top = translateY + (normalizedShearY * width / 2d) + (normalizedScaleY * height / 2d) - (height / 2d);

            if (!exact) {
                report.Add(
                    OfficeDiagnosticSeverity.Warning,
                    "PageElements",
                    $"Native Google Slides element '{element.ObjectId ?? "unspecified"}' uses a skewed or degenerate affine transform that PowerPoint cannot represent exactly; rotation, reflection, size, and position were approximated.",
                    code: "SLIDES.IMPORT.TRANSFORM_PARTIAL",
                    action: TranslationAction.Flatten);
            }

            return new ElementGeometry(left, top, width, height, rotationRadians * (180d / Math.PI), verticalFlip);
        }

        private static void ApplyTransform(PowerPointShape shape, ElementGeometry geometry) {
            if (Math.Abs(geometry.Rotation) > 0.0000001) shape.Rotation = geometry.Rotation;
            if (geometry.VerticalFlip) shape.VerticalFlip = true;
        }

        private static void ApplyShapeStyle(PowerPointShape target, GoogleSlidesApiShape source, TranslationReport report, string? objectId) {
            GoogleSlidesApiShapeBackgroundFill? background = source.ShapeProperties?.ShapeBackgroundFill;
            if (background != null) {
                if (string.Equals(background.PropertyState, "NOT_RENDERED", StringComparison.OrdinalIgnoreCase)) {
                    target.FillColor = OfficeColor.White;
                    target.FillTransparency = 100;
                } else if (background.SolidFill?.Color?.RgbColor is GoogleSlidesApiRgbColor fillColor) {
                    target.FillColor = OfficeColor.Parse(ToHex(fillColor), OfficeColorSyntax.Hex);
                    if (background.SolidFill.Alpha.HasValue) {
                        target.FillTransparency = ToTransparency(background.SolidFill.Alpha.Value);
                    }
                } else if (background.SolidFill != null) {
                    AddShapeStyleDiagnostic(report, objectId, "fill uses a theme color that cannot be resolved without its inherited color scheme");
                }
            }

            GoogleSlidesApiOutline? outline = source.ShapeProperties?.Outline;
            if (outline == null) return;
            if (string.Equals(outline.PropertyState, "NOT_RENDERED", StringComparison.OrdinalIgnoreCase)) {
                target.OutlineColor = null;
                target.OutlineWidth = global::OfficeIMO.OfficeLength.Points(0);
                return;
            }

            GoogleSlidesApiSolidFill? outlineFill = outline.OutlineFill?.SolidFill;
            if (outlineFill?.Color?.RgbColor is GoogleSlidesApiRgbColor outlineColor) {
                target.OutlineColor = OfficeColor.Parse(ToHex(outlineColor), OfficeColorSyntax.Hex);
            } else if (outlineFill != null) {
                AddShapeStyleDiagnostic(report, objectId, "outline uses a theme color that cannot be resolved without its inherited color scheme");
            }
            if (outline.Weight != null) {
                target.OutlineWidth = global::OfficeIMO.OfficeLength.Points(Math.Max(0, ToPoints(outline.Weight)));
            }
            if (outlineFill?.Alpha is double alpha && Math.Abs(alpha - 1d) > 0.0000001) {
                AddShapeStyleDiagnostic(report, objectId, "outline transparency is not representable by the current PowerPoint shape API");
            }
            if (!string.IsNullOrWhiteSpace(outline.DashStyle)
                && !string.Equals(outline.DashStyle, "SOLID", StringComparison.OrdinalIgnoreCase)
                && !string.Equals(outline.DashStyle, "DASH_STYLE_UNSPECIFIED", StringComparison.OrdinalIgnoreCase)) {
                AddShapeStyleDiagnostic(report, objectId, $"outline dash style '{outline.DashStyle}' is not preserved by the Google Slides round-trip model");
            }
        }

        private static void AddShapeStyleDiagnostic(TranslationReport report, string? objectId, string detail) {
            report.Add(
                OfficeDiagnosticSeverity.Warning,
                "Shapes",
                $"Native Google Slides shape '{objectId ?? "unspecified"}' {detail}; Drive-export import remains the fidelity fallback.",
                code: "SLIDES.IMPORT.SHAPE_STYLE_PARTIAL",
                action: TranslationAction.Flatten);
        }

        private readonly struct ElementGeometry {
            internal ElementGeometry(double left, double top, double width, double height, double rotation, bool verticalFlip) {
                Left = left;
                Top = top;
                Width = width;
                Height = height;
                Rotation = rotation;
                VerticalFlip = verticalFlip;
            }

            internal double Left { get; }
            internal double Top { get; }
            internal double Width { get; }
            internal double Height { get; }
            internal double Rotation { get; }
            internal bool VerticalFlip { get; }
        }

        private static string ToHex(GoogleSlidesApiRgbColor color) => $"{ToByte(color.Red):X2}{ToByte(color.Green):X2}{ToByte(color.Blue):X2}";
        private static int ToByte(double component) => Math.Max(0, Math.Min(255, (int)Math.Round(component * 255d)));
        private static int ToTransparency(double alpha) => (int)Math.Round((1d - Math.Max(0d, Math.Min(1d, alpha))) * 100d);
        private static bool TryMapShapeType(string? shapeType, out OfficePresetShapeType mapped) {
            switch (shapeType) {
                case "RECTANGLE": mapped = OfficePresetShapeType.Rectangle; return true;
                case "ROUND_RECTANGLE": mapped = OfficePresetShapeType.RoundRectangle; return true;
                case "ELLIPSE": mapped = OfficePresetShapeType.Ellipse; return true;
                case "TRIANGLE": mapped = OfficePresetShapeType.Triangle; return true;
                case "RIGHT_TRIANGLE": mapped = OfficePresetShapeType.RightTriangle; return true;
                case "PARALLELOGRAM": mapped = OfficePresetShapeType.Parallelogram; return true;
                case "TRAPEZOID": mapped = OfficePresetShapeType.Trapezoid; return true;
                case "DIAMOND": mapped = OfficePresetShapeType.Diamond; return true;
                case "RIGHT_ARROW": mapped = OfficePresetShapeType.RightArrow; return true;
                default: mapped = default; return false;
            }
        }

        private static OfficeImageFormat DetectImageType(byte[] bytes) {
            if (bytes.Length >= 8
                && bytes[0] == 0x89
                && bytes[1] == 0x50
                && bytes[2] == 0x4E
                && bytes[3] == 0x47) {
                return OfficeImageFormat.Png;
            }
            if (bytes.Length >= 6
                && bytes[0] == 0x47
                && bytes[1] == 0x49
                && bytes[2] == 0x46
                && bytes[3] == 0x38
                && (bytes[4] == 0x37 || bytes[4] == 0x39)
                && bytes[5] == 0x61) {
                return OfficeImageFormat.Gif;
            }
            return OfficeImageFormat.Jpeg;
        }

        private static Uri GetTrustedImageUrl(string value) {
            if (!Uri.TryCreate(value, UriKind.Absolute, out Uri? uri)
                || !string.Equals(uri.Scheme, Uri.UriSchemeHttps,
                    StringComparison.OrdinalIgnoreCase)
                || !uri.IsDefaultPort && uri.Port != 443
                || !IsGoogleContentHost(uri.Host)) {
                throw new InvalidDataException(
                    "Native Google Slides image URLs must use HTTPS on a Google content host.");
            }
            return uri;
        }

        private static bool IsGoogleContentHost(string host) =>
            string.Equals(host, "googleusercontent.com",
                StringComparison.OrdinalIgnoreCase)
            || host.EndsWith(".googleusercontent.com",
                StringComparison.OrdinalIgnoreCase);

        private static void EnsurePresentation(GoogleDriveFile file, string id) {
            if (!string.Equals(file.MimeType, GoogleDriveMimeTypes.Presentation, StringComparison.Ordinal)) throw new InvalidOperationException($"Drive file '{id}' is not a Google presentation.");
        }

        private static void EnsureDownloadable(GoogleDriveFile file, string id) {
            if (file.Capabilities != null && !file.Capabilities.CanDownload) throw new InvalidOperationException($"Drive file '{id}' cannot be exported by the current principal.");
        }

        private static GooglePresentationReference Reference(GoogleDriveFile file, string id, TranslationReport report, GoogleSlidesApiPresentationResponse? native = null) => new GooglePresentationReference {
            PresentationId = native?.PresentationId ?? file.Id ?? id, FileId = file.Id ?? id, Name = native?.Title ?? file.Name, MimeType = file.MimeType,
            WebViewLink = file.WebViewLink, RevisionId = native?.RevisionId, DriveVersion = file.Version, ModifiedTime = file.ModifiedTime, Report = report,
        };
    }
}
