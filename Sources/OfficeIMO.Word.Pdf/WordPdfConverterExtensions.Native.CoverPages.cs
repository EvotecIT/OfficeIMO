using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        internal const long NativeVmlImageMaxBytes = 32L * 1024L * 1024L;
        private const double MaxNativeVmlLengthPoints = 1_000_000D;
        private const double MaxNativeVmlTextPathFontSizePoints = 400D;


        private static bool TryRenderNativeCoverPageCanvas(INativePdfFlow pdf, WordDocument document, OfficeXmlNode sdtBlock, WordSection section, WordPdfExportOptions? options) {
            OfficeXmlNode content = sdtBlock.WChild("sdtContent");
            if (content.IsNone || !HasNativeVmlCoverDrawing(content)) {
                return false;
            }

            global::OfficeIMO.OfficePageSize pageSize = GetNativePageSize(section, options);
            var rootFrame = new NativeVmlFrame(0D, 0D, pageSize.Width.ToPoints(), pageSize.Height.ToPoints(), pageSize.Width.ToPoints(), pageSize.Height.ToPoints(), 0D, 0D);
            bool rendered = false;
            pdf.Canvas(canvas => rendered = RenderNativeVmlCoverChildren(canvas, document, content.SelectedChildren(), rootFrame, pageSize.Width.ToPoints(), pageSize.Height.ToPoints(), options?.CancellationToken ?? default) || rendered);
            return rendered;
        }


        // The VML copy beside a drawing is only a fallback: the drawing itself is laid out with the cover's own paragraphs.
        private static bool HasNativeVmlCoverDrawing(OfficeXmlNode element) {
            foreach (OfficeXmlNode descendant in element.SelectedChildren()) {
                string localName = descendant.LocalName;
                if ((localName == "group" || localName == "shape" || localName == "rect" || localName == "line" || localName == "oval" || localName == "roundrect") &&
                    descendant.NamespaceUri == "urn:schemas-microsoft-com:vml" &&
                    IsNativeVmlPositionedCoverElement(descendant) || HasNativeVmlCoverDrawing(descendant)) {
                    return true;
                }
            }

            return false;
        }

        private static bool IsNativeVmlPositionedCoverElement(OfficeXmlNode element) {
            Dictionary<string, string> style = ParseNativeVmlStyle(GetNativeOpenXmlAttribute(element, "style"));
            return style.TryGetValue("position", out string? position) && position.Equals("absolute", StringComparison.OrdinalIgnoreCase) ||
                   style.ContainsKey("mso-left-percent") ||
                   style.ContainsKey("mso-top-percent") ||
                   style.ContainsKey("margin-left") ||
                   style.ContainsKey("margin-top") ||
                   style.ContainsKey("left") ||
                   style.ContainsKey("top");
        }


        private static bool RenderNativeVmlCoverChildren(PdfCore.PdfPageCanvas canvas, WordDocument document, IEnumerable<OfficeXmlNode> children, NativeVmlFrame frame, double pageWidth, double pageHeight, CancellationToken cancellationToken) {
            bool rendered = false;
            foreach (OfficeXmlNode child in OrderNativeVmlCoverChildren(children)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (child.NamespaceUri == "urn:schemas-microsoft-com:vml") {
                    if (child.LocalName == "group") {
                        rendered = RenderNativeVmlGroup(canvas, document, child, frame, pageWidth, pageHeight, cancellationToken) || rendered;
                    } else if (child.LocalName == "shape" || child.LocalName == "rect" || child.LocalName == "line" || child.LocalName == "oval" || child.LocalName == "roundrect") {
                        rendered = RenderNativeVmlShape(canvas, document, child, frame, pageWidth, pageHeight, cancellationToken) || rendered;
                    }

                    continue;
                }

                rendered = RenderNativeVmlCoverChildren(canvas, document, child.SelectedChildren(), frame, pageWidth, pageHeight, cancellationToken) || rendered;
            }

            return rendered;
        }

        private static IEnumerable<OfficeXmlNode> OrderNativeVmlCoverChildren(IEnumerable<OfficeXmlNode> children) {
            List<OfficeXmlNode> childList = children.SelectMany(EnumerateNativeVmlCoverRenderElements).ToList();
            if (childList.Count <= 1) {
                return childList;
            }

            return childList
                .Select((Element, Index) => new {
                    Element,
                    Index,
                    ZIndex = GetNativeVmlEffectiveZIndex(Element)
                })
                .OrderBy(item => item.ZIndex ?? 0D)
                .ThenBy(item => item.Index)
                .Select(item => item.Element);
        }

        private static IEnumerable<OfficeXmlNode> EnumerateNativeVmlCoverRenderElements(OfficeXmlNode element) {
            if (element.NamespaceUri == "urn:schemas-microsoft-com:vml") {
                if (element.LocalName == "group" ||
                    element.LocalName == "shape" ||
                    element.LocalName == "rect" ||
                    element.LocalName == "line" ||
                    element.LocalName == "oval" ||
                    element.LocalName == "roundrect") {
                    yield return element;
                }

                yield break;
            }

            foreach (OfficeXmlNode child in element.SelectedChildren()) {
                foreach (OfficeXmlNode descendant in EnumerateNativeVmlCoverRenderElements(child)) {
                    yield return descendant;
                }
            }
        }

        private static double? GetNativeVmlEffectiveZIndex(OfficeXmlNode element) {
            if (element.NamespaceUri == "urn:schemas-microsoft-com:vml") {
                return GetNativeVmlZIndex(element);
            }

            double? zIndex = null;
            foreach (OfficeXmlNode descendant in element.DescendantElements()) {
                if (descendant.NamespaceUri != "urn:schemas-microsoft-com:vml" ||
                    !IsNativeVmlPositionedCoverElement(descendant)) {
                    continue;
                }

                double? descendantZIndex = GetNativeVmlZIndex(descendant);
                if (!descendantZIndex.HasValue) {
                    continue;
                }

                zIndex = zIndex.HasValue ? Math.Min(zIndex.Value, descendantZIndex.Value) : descendantZIndex.Value;
            }

            return zIndex;
        }

        private static double? GetNativeVmlZIndex(OfficeXmlNode element) {
            if (element.NamespaceUri != "urn:schemas-microsoft-com:vml") {
                return null;
            }

            Dictionary<string, string> style = ParseNativeVmlStyle(GetNativeOpenXmlAttribute(element, "style"));
            return style.TryGetValue("z-index", out string? value) ? ParseNativeVmlDouble(value) : null;
        }


        private static bool RenderNativeVmlGroup(PdfCore.PdfPageCanvas canvas, WordDocument document, OfficeXmlNode group, NativeVmlFrame parentFrame, double pageWidth, double pageHeight, CancellationToken cancellationToken) {
            if (group.Ancestors().Count(ancestor => ancestor.Is(WordXml.V, "group")) >= 32)
                throw new InvalidDataException("Word shape group nesting exceeds the PDF export limit of 32 levels.");
            if (!TryGetNativeVmlBox(group, parentFrame, pageWidth, pageHeight, out NativeVmlBox box)) {
                return RenderNativeVmlCoverChildren(canvas, document, group.Elements(), parentFrame, pageWidth, pageHeight, cancellationToken);
            }

            (double coordWidth, double coordHeight) = GetNativeVmlCoordSize(group, box.Width, box.Height);
            (double coordOriginX, double coordOriginY) = GetNativeVmlCoordOrigin(group);
            var frame = new NativeVmlFrame(box.X, box.Y, box.Width, box.Height, coordWidth, coordHeight, coordOriginX, coordOriginY);
            return RenderNativeVmlCoverChildren(canvas, document, group.Elements(), frame, pageWidth, pageHeight, cancellationToken);
        }

        private static bool RenderNativeVmlShape(PdfCore.PdfPageCanvas canvas, WordDocument document, OfficeXmlNode element, NativeVmlFrame frame, double pageWidth, double pageHeight, CancellationToken cancellationToken) {
            bool isLine = element.LocalName.Equals("line", StringComparison.OrdinalIgnoreCase);
            if (IsNativeVmlHidden(element) ||
                !TryGetNativeVmlBox(element, frame, pageWidth, pageHeight, out NativeVmlBox box) ||
                (!isLine && (box.Width <= 0D || box.Height <= 0D)) ||
                (isLine && box.Width <= 0D && box.Height <= 0D)) {
                return false;
            }

            bool renderedImage = TryRenderNativeVmlImage(canvas, document, element, box, pageWidth, pageHeight, cancellationToken);
            bool rendered = renderedImage;
            if ((ShouldRenderNativeVmlShapeFallback(element) || renderedImage) &&
                TryCreateNativeVmlShape(element, box.Width, box.Height, frame, out OfficeShape? shape) &&
                shape != null) {
                if (renderedImage) {
                    shape.FillColor = null;
                    shape.FillGradient = null;
                }

                bool hasVisibleFrame = !renderedImage || shape.StrokeColor.HasValue || shape.Shadow != null || shape.Kind == OfficeShapeKind.Line;
                if (hasVisibleFrame && IsNativeVmlBoxVisibleOnPage(box, pageWidth, pageHeight)) {
                    RenderNativeVmlVisible(canvas, box, pageWidth, pageHeight, target => target.Shape(shape, global::OfficeIMO.OfficeLength.Points(box.X), global::OfficeIMO.OfficeLength.Points(box.Y), new PdfCore.PdfDrawingStyle { Decorative = true }));
                    rendered = true;
                }
            }

            IReadOnlyList<PdfCore.PdfTextRun> textRuns = GetNativeVmlTextRuns(document, element);
            if (textRuns.Count > 0) {
                PdfCore.PdfCanvasTextBoxStyle style = CreateNativeVmlTextBoxStyle(document, element, textRuns);
                KeepNativeVmlTextArea(style, box);
                double textRotation = GetNativeVmlRotationDegrees(element) ?? 0D;
                if (IsNativeVmlBoxVisibleOnPage(box, pageWidth, pageHeight)) {
                    RenderNativeVmlVisible(canvas, box, pageWidth, pageHeight, target => target.TextBox(textRuns, global::OfficeIMO.OfficeLength.Points(box.X), global::OfficeIMO.OfficeLength.Points(box.Y), global::OfficeIMO.OfficeLength.Points(box.Width), global::OfficeIMO.OfficeLength.Points(box.Height), style, textRotation));
                    rendered = true;
                }
            }

            return rendered;
        }

        private static bool ShouldRenderNativeVmlShapeFallback(OfficeXmlNode element) => element.Child(WordXml.V, "imagedata").IsNone;

        private static bool TryRenderNativeVmlImage(PdfCore.PdfPageCanvas canvas, WordDocument document, OfficeXmlNode element, NativeVmlBox box, double pageWidth, double pageHeight, CancellationToken cancellationToken) {
            OfficeXmlNode imageData = element.Child(WordXml.V, "imagedata");
            if (imageData.IsNone ||
                !IsNativeVmlBoxVisibleOnPage(box, pageWidth, pageHeight) ||
                !TryGetNativeVmlImageBytes(document, element, imageData, out byte[]? imageBytes, cancellationToken) ||
                imageBytes == null ||
                !TryPrepareNativePdfImageBytes(imageBytes, out byte[] preparedBytes, out _, cancellationToken)) {
                return false;
            }
            preparedBytes = ApplyNativePictureEffects(preparedBytes, default, imageData, null, "VML image", cancellationToken);

            double rotation = GetNativeVmlRotationDegrees(element) ?? 0D;
            bool horizontalFlip = false;
            bool verticalFlip = false;
            string? flip = GetNativeVmlFlip(element);
            if (!string.IsNullOrWhiteSpace(flip)) {
                horizontalFlip = flip!.IndexOf("x", StringComparison.OrdinalIgnoreCase) >= 0;
                verticalFlip = flip.IndexOf("y", StringComparison.OrdinalIgnoreCase) >= 0;
            }

            RenderNativeVmlVisible(canvas, box, pageWidth, pageHeight, target => target.Image(
                preparedBytes,
                global::OfficeIMO.OfficeLength.Points(box.X),
                global::OfficeIMO.OfficeLength.Points(box.Y),
                global::OfficeIMO.OfficeLength.Points(box.Width),
                global::OfficeIMO.OfficeLength.Points(box.Height),
                new PdfCore.PdfImageStyle {
                    Fit = OfficeImageFit.Stretch
                },
                rotation: rotation,
                horizontalFlip: horizontalFlip,
                verticalFlip: verticalFlip));
            return true;
        }

        private static bool TryGetNativeVmlImageBytes(WordDocument document, OfficeXmlNode element, OfficeXmlNode imageData, out byte[]? imageBytes, CancellationToken cancellationToken) {
            imageBytes = null;
            string? relationshipId = imageData.Attribute(WordXml.R, "id") ?? GetNativeOpenXmlAttribute(imageData, "id");
            if (string.IsNullOrWhiteSpace(relationshipId)) {
                return false;
            }

            // The part is read no further than the limit; a larger part counts as found but unreadable.
            if (!TryGetNativeVmlImagePart(document, element, relationshipId!, out byte[]? imagePart) || imagePart == null) {
                return false;
            }

            using Stream stream = new MemoryStream(imagePart, writable: false);
            return TryReadNativeVmlImageBytes(stream, NativeVmlImageMaxBytes, out imageBytes, cancellationToken);
        }

        internal static bool TryReadNativeVmlImageBytes(Stream stream, long maxBytes, out byte[]? imageBytes, CancellationToken cancellationToken = default) {
            imageBytes = null;
            if (stream == null || maxBytes <= 0L) {
                return false;
            }
            cancellationToken.ThrowIfCancellationRequested();

            if (stream.CanSeek && stream.Length > maxBytes) {
                return false;
            }

            using var memory = new MemoryStream(stream.CanSeek && stream.Length > 0L && stream.Length <= int.MaxValue ? (int)stream.Length : 0);
            byte[] buffer = new byte[81920];
            long totalRead = 0L;
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int bytesRead = stream.Read(buffer, 0, buffer.Length);
                if (bytesRead == 0) {
                    break;
                }

                totalRead += bytesRead;
                if (totalRead > maxBytes) {
                    return false;
                }

                memory.Write(buffer, 0, bytesRead);
            }

            if (memory.Length == 0L) {
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            imageBytes = memory.ToArray();
            return true;
        }

        // The image part is looked up from the main document part, then each header and footer part, then the part
        // that holds the shape.
        private static bool TryGetNativeVmlImagePart(WordDocument document, OfficeXmlNode element, string relationshipId, out byte[]? imagePart) {
            if (document.DocumentNode().TryGetRelatedImagePartBytes(relationshipId, NativeVmlImageMaxBytes, out imagePart)) {
                return true;
            }

            foreach (OfficeXmlNode root in document.HeaderFooterRootNodes()) {
                if (root.TryGetRelatedImagePartBytes(relationshipId, NativeVmlImageMaxBytes, out imagePart)) {
                    return true;
                }
            }

            return element.TryGetRelatedImagePartBytes(relationshipId, NativeVmlImageMaxBytes, out imagePart);
        }

        private static bool TryCreateNativeVmlShape(OfficeXmlNode element, double width, double height, NativeVmlFrame frame, out OfficeShape? shape) {
            shape = null;
            string localName = element.LocalName;
            if (localName == "line") {
                (double x1, double y1) = ParseNativeShapePoint(GetNativeOpenXmlAttribute(element, "from") ?? "0pt,0pt", frame);
                (double x2, double y2) = ParseNativeShapePoint(GetNativeOpenXmlAttribute(element, "to") ?? (width.ToString(CultureInfo.InvariantCulture) + "pt,0pt"), frame);
                double minX = Math.Min(x1, x2);
                double minY = Math.Min(y1, y2);
                shape = OfficeShape.Line(x1 - minX, y1 - minY, x2 - minX, y2 - minY);
            } else if (localName == "rect") {
                shape = OfficeShape.Rectangle(width, height);
            } else if (localName == "oval") {
                shape = OfficeShape.Ellipse(width, height);
            } else if (localName == "roundrect") {
                shape = OfficeShape.RoundedRectangle(width, height, GetNativeVmlRoundRectCornerRadius(element, width, height));
            } else if (TryCreateNativeVmlPathShape(element, width, height, out shape)) {
            } else if (TryCreateNativeVmlBuiltInShapeType(element, width, height, out shape)) {
            } else {
                shape = OfficeShape.Rectangle(width, height);
            }

            if (shape == null) {
                return false;
            }

            ApplyNativeVmlShapeStyle(shape, element);
            ApplyNativeVmlShapeTransform(shape, element);
            bool hasFill = shape.Kind != OfficeShapeKind.Line && (shape.FillColor.HasValue || shape.FillGradient != null);
            bool hasStroke = shape.StrokeColor.HasValue && shape.StrokeWidth > 0D;
            if (!hasFill && !hasStroke) {
                shape = null;
                return false;
            }

            return true;
        }

        private static bool TryCreateNativeVmlPathShape(OfficeXmlNode element, double width, double height, out OfficeShape? shape) {
            shape = null;
            OfficeXmlNode shapeType = GetNativeVmlReferencedShapeTypeElement(element);
            string? path = GetNativeOpenXmlAttribute(element, "path");
            if (string.IsNullOrWhiteSpace(path) && shapeType.Exists) {
                path = GetNativeOpenXmlAttribute(shapeType, "path") ?? GetNativeOpenXmlAttribute(shapeType, "edgepath");
            }

            if (string.IsNullOrWhiteSpace(path)) {
                return false;
            }

            (double coordWidth, double coordHeight) = GetNativeVmlCoordSize(element, shapeType, width, height);
            IReadOnlyDictionary<string, double> formulaValues = GetNativeVmlFormulaValues(element, shapeType, coordWidth, coordHeight);
            if (TryCreateNativeVmlCommandPath(path!, coordWidth, coordHeight, width, height, formulaValues, out shape)) {
                return true;
            }

            string resolvedPath = ResolveNativeVmlFormulaReferences(path!, formulaValues);
            MatchCollection matches = Regex.Matches(resolvedPath, NativeVmlNumberPattern);
            if (matches.Count < 6) {
                return false;
            }

            var points = new List<OfficePoint>();
            for (int i = 0; i + 1 < matches.Count; i += 2) {
                if (!OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(matches[i].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double x) ||
                    !OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(matches[i + 1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out double y)) {
                    return false;
                }

                points.Add(new OfficePoint(x / coordWidth * width, y / coordHeight * height));
            }

            if (points.Count < 3) {
                return false;
            }

            try {
                shape = OfficeShape.Polygon(points);
                return true;
            } catch (ArgumentException) {
                shape = null;
                return false;
            }
        }

        private static bool TryCreateNativeVmlBuiltInShapeType(OfficeXmlNode element, double width, double height, out OfficeShape? shape) {
            shape = null;
            string? type = GetNativeOpenXmlAttribute(element, "type");
            if (!string.Equals(type, "#_x0000_t15", StringComparison.OrdinalIgnoreCase)) {
                return false;
            }

            (double coordWidth, _) = GetNativeVmlCoordSize(element, 21600D, 21600D);
            double adjustment = GetNativeVmlFirstAdjustment(element, 16200D);
            double adjustedX = coordWidth > 0D
                ? Math.Max(0D, Math.Min(coordWidth, adjustment)) / coordWidth * width
                : width * 0.75D;

            shape = OfficeShape.Polygon(
                new OfficePoint(adjustedX, 0D),
                new OfficePoint(0D, 0D),
                new OfficePoint(0D, height),
                new OfficePoint(adjustedX, height),
                new OfficePoint(width, height / 2D));
            return true;
        }

        private static bool TryCreateNativeVmlCommandPath(string path, double coordWidth, double coordHeight, double width, double height, IReadOnlyDictionary<string, double> formulaValues, out OfficeShape? shape) {
            shape = null;
            var commands = new List<OfficePathCommand>();
            double currentX = 0D;
            double currentY = 0D;
            // Where the current subpath starts; closing it returns the pen there.
            double subpathX = 0D;
            double subpathY = 0D;
            int index = 0;
            bool moved = false;

            while (index < path.Length) {
                if (TryReadNativeVmlCurveCommand(path, index, out string? curveCommand)) {
                    int curveStart = index + 2;
                    index = FindNativeVmlPathSegmentEnd(path, curveStart, formulaValues);
                    List<double> values = ParseNativeVmlPathPairs(path.Substring(curveStart, index - curveStart), formulaValues)
                        .SelectMany(pair => new[] { pair.X, pair.Y }).ToList();
                    OfficePoint Scale(OfficePoint point) => new(ScaleNativeVmlPathX(point.X, coordWidth, width), ScaleNativeVmlPathY(point.Y, coordHeight, height));
                    foreach (OfficePathCommand curve in CreateNativeVmlCurveCommands(curveCommand!, values, ref currentX, ref currentY, ref moved)) {
                        if (curve.Kind == OfficePathCommandKind.MoveTo) { subpathX = curve.Point.X; subpathY = curve.Point.Y; }
                        commands.Add(curve.Kind switch {
                            OfficePathCommandKind.MoveTo => OfficePathCommand.MoveTo(Scale(curve.Point)),
                            OfficePathCommandKind.LineTo => OfficePathCommand.LineTo(Scale(curve.Point)),
                            _ => OfficePathCommand.CubicBezierTo(Scale(curve.ControlPoint1), Scale(curve.ControlPoint2), Scale(curve.Point))
                        });
                    }
                    continue;
                }

                char command = char.ToLowerInvariant(path[index]);
                if (!IsNativeVmlPathCommand(command)) {
                    index++;
                    continue;
                }

                index++;
                if (command == 'e') {
                    break;
                }

                if (command == 'x') {
                    // Close takes no parameters, so a command can follow it directly (xwa..., xm...).
                    commands.Add(OfficePathCommand.Close());
                    currentX = subpathX;
                    currentY = subpathY;
                    continue;
                }

                int start = index;
                index = FindNativeVmlPathSegmentEnd(path, index, formulaValues);
                string segment = path.Substring(start, index - start);

                List<(double X, double Y)> pairs = ParseNativeVmlPathPairs(segment, formulaValues);
                if (command == 'm' && pairs.Count == 0) {
                    pairs.Add((0D, 0D));
                }

                if (command is 'c' or 'v' or 'q') {
                    if (!moved) {
                        commands.Add(OfficePathCommand.MoveTo(0D, 0D));
                        moved = true;
                    }

                    if (command == 'c') {
                        for (int i = 0; i + 2 < pairs.Count; i += 3) {
                            (double control1X, double control1Y) = pairs[i];
                            (double control2X, double control2Y) = pairs[i + 1];
                            (double endX, double endY) = pairs[i + 2];
                            commands.Add(OfficePathCommand.CubicBezierTo(
                                new OfficePoint(ScaleNativeVmlPathX(control1X, coordWidth, width), ScaleNativeVmlPathY(control1Y, coordHeight, height)),
                                new OfficePoint(ScaleNativeVmlPathX(control2X, coordWidth, width), ScaleNativeVmlPathY(control2Y, coordHeight, height)),
                                new OfficePoint(ScaleNativeVmlPathX(endX, coordWidth, width), ScaleNativeVmlPathY(endY, coordHeight, height))));
                            currentX = endX;
                            currentY = endY;
                        }
                    } else if (command == 'v') {
                        for (int i = 0; i + 2 < pairs.Count; i += 3) {
                            (double control1OffsetX, double control1OffsetY) = pairs[i];
                            (double control2OffsetX, double control2OffsetY) = pairs[i + 1];
                            (double endOffsetX, double endOffsetY) = pairs[i + 2];
                            double control1X = currentX + control1OffsetX;
                            double control1Y = currentY + control1OffsetY;
                            double control2X = currentX + control2OffsetX;
                            double control2Y = currentY + control2OffsetY;
                            double endX = currentX + endOffsetX;
                            double endY = currentY + endOffsetY;
                            commands.Add(OfficePathCommand.CubicBezierTo(
                                new OfficePoint(ScaleNativeVmlPathX(control1X, coordWidth, width), ScaleNativeVmlPathY(control1Y, coordHeight, height)),
                                new OfficePoint(ScaleNativeVmlPathX(control2X, coordWidth, width), ScaleNativeVmlPathY(control2Y, coordHeight, height)),
                                new OfficePoint(ScaleNativeVmlPathX(endX, coordWidth, width), ScaleNativeVmlPathY(endY, coordHeight, height))));
                            currentX = endX;
                            currentY = endY;
                        }
                    } else {
                        for (int i = 0; i + 1 < pairs.Count; i += 2) {
                            (double controlX, double controlY) = pairs[i];
                            (double endX, double endY) = pairs[i + 1];
                            double control1X = currentX + (controlX - currentX) * 2D / 3D;
                            double control1Y = currentY + (controlY - currentY) * 2D / 3D;
                            double control2X = endX + (controlX - endX) * 2D / 3D;
                            double control2Y = endY + (controlY - endY) * 2D / 3D;

                            commands.Add(OfficePathCommand.CubicBezierTo(
                                new OfficePoint(ScaleNativeVmlPathX(control1X, coordWidth, width), ScaleNativeVmlPathY(control1Y, coordHeight, height)),
                                new OfficePoint(ScaleNativeVmlPathX(control2X, coordWidth, width), ScaleNativeVmlPathY(control2Y, coordHeight, height)),
                                new OfficePoint(ScaleNativeVmlPathX(endX, coordWidth, width), ScaleNativeVmlPathY(endY, coordHeight, height))));
                            currentX = endX;
                            currentY = endY;
                        }
                    }

                    continue;
                }

                foreach ((double x, double y) in pairs) {
                    if (command == 'm') {
                        currentX = x;
                        currentY = y;
                        subpathX = x;
                        subpathY = y;
                        commands.Add(OfficePathCommand.MoveTo(
                            ScaleNativeVmlPathX(currentX, coordWidth, width),
                            ScaleNativeVmlPathY(currentY, coordHeight, height)));
                        moved = true;
                    } else if (command == 't') {
                        currentX += x;
                        currentY += y;
                        subpathX = currentX;
                        subpathY = currentY;
                        commands.Add(OfficePathCommand.MoveTo(
                            ScaleNativeVmlPathX(currentX, coordWidth, width),
                            ScaleNativeVmlPathY(currentY, coordHeight, height)));
                        moved = true;
                    } else if (command == 'l') {
                        if (!moved) {
                            commands.Add(OfficePathCommand.MoveTo(0D, 0D));
                            moved = true;
                        }

                        currentX = x;
                        currentY = y;
                        commands.Add(OfficePathCommand.LineTo(
                            ScaleNativeVmlPathX(currentX, coordWidth, width),
                            ScaleNativeVmlPathY(currentY, coordHeight, height)));
                    } else if (command == 'r') {
                        if (!moved) {
                            commands.Add(OfficePathCommand.MoveTo(0D, 0D));
                            moved = true;
                        }

                        currentX += x;
                        currentY += y;
                        commands.Add(OfficePathCommand.LineTo(
                            ScaleNativeVmlPathX(currentX, coordWidth, width),
                            ScaleNativeVmlPathY(currentY, coordHeight, height)));
                    }
                }
            }

            int drawingCommands = commands.Count(command => command.Kind != OfficePathCommandKind.Close);
            if (drawingCommands < 2) {
                return false;
            }

            try {
                shape = OfficeShape.Path(commands);
                return true;
            } catch (ArgumentException) {
                shape = null;
                return false;
            }
        }

        /// <summary>Recognises the two-letter VML arc (at, ar, wa, wr) and elliptical quadrant (qx, qy) commands.</summary>
        private static bool TryReadNativeVmlCurveCommand(string path, int index, out string? command) {
            command = null;
            if (index + 1 >= path.Length || (index > 0 && char.IsLetter(path[index - 1]) && !EndsNativeVmlParameterlessCommand(path, index))) return false;
            string token = path.Substring(index, 2).ToLowerInvariant();
            if (token is not ("at" or "ar" or "wa" or "wr" or "qx" or "qy")) return false;
            if (index + 2 < path.Length && char.IsLetter(path[index + 2])) return false;
            command = token;
            return true;
        }

        /// <summary>
        /// Builds VML arcs and quadrants, in VML coordinates, as cubic curves. Arcs take a bounding box and two radial
        /// points (l t r b x1 y1 x2 y2); at and ar run counter-clockwise, wa and wr clockwise; ar and wr start a new
        /// subpath, at and wa draw a line to the arc start. Quadrants run to each point, alternating the start tangent.
        /// </summary>
        private static List<OfficePathCommand> CreateNativeVmlCurveCommands(string command, IReadOnlyList<double> values,
            ref double currentX, ref double currentY, ref bool moved) {
            var commands = new List<OfficePathCommand>();
            if (command is "qx" or "qy") {
                if (!moved) { commands.Add(OfficePathCommand.MoveTo(currentX, currentY)); moved = true; }
                const double k = 0.5522847498307936D;
                bool horizontal = command == "qx";
                for (int i = 0; i + 1 < values.Count; i += 2) {
                    double endX = values[i], endY = values[i + 1];
                    commands.Add(horizontal
                        ? OfficePathCommand.CubicBezierTo(currentX + (k * (endX - currentX)), currentY, endX, endY + (k * (currentY - endY)), endX, endY)
                        : OfficePathCommand.CubicBezierTo(currentX, currentY + (k * (endY - currentY)), endX + (k * (currentX - endX)), endY, endX, endY));
                    currentX = endX; currentY = endY;
                    horizontal = !horizontal;
                }
                return commands;
            }

            bool clockwise = command is "wa" or "wr";
            bool newSubpath = command is "ar" or "wr";
            for (int i = 0; i + 7 < values.Count; i += 8) {
                double left = values[i], top = values[i + 1], right = values[i + 2], bottom = values[i + 3];
                double radiusX = Math.Abs(right - left) / 2D, radiusY = Math.Abs(bottom - top) / 2D;
                double centerX = (left + right) / 2D, centerY = (top + bottom) / 2D;
                if (!(radiusX > 0D) || !(radiusY > 0D)) continue;
                // The radial points give directions from the centre; convert them to the ellipse's parametric angles.
                double start = Math.Atan2((values[i + 5] - centerY) / radiusY, (values[i + 4] - centerX) / radiusX);
                double end = Math.Atan2((values[i + 7] - centerY) / radiusY, (values[i + 6] - centerX) / radiusX);
                double sweep = end - start;
                if (clockwise) { while (sweep <= 0D) sweep += Math.PI * 2D; } else { while (sweep >= 0D) sweep -= Math.PI * 2D; }
                var arcStart = new OfficePoint(centerX + (Math.Cos(start) * radiusX), centerY + (Math.Sin(start) * radiusY));
                commands.Add(newSubpath || !moved ? OfficePathCommand.MoveTo(arcStart) : OfficePathCommand.LineTo(arcStart));
                moved = true;
                commands.AddRange(OfficeGeometry.CreateEllipticalArcCubicBezierCommands(arcStart, radiusX, radiusY, start, sweep));
                currentX = commands[commands.Count - 1].Point.X; currentY = commands[commands.Count - 1].Point.Y;
            }
            return commands;
        }

        /// <summary>Whether the letters before <paramref name="index"/> end a command without parameters (x, e, nf, ns).</summary>
        private static bool EndsNativeVmlParameterlessCommand(string path, int index) {
            char previous = char.ToLowerInvariant(path[index - 1]);
            if (previous is 'f' or 's') return index > 1 && char.ToLowerInvariant(path[index - 2]) == 'n';
            return previous is 'x' or 'e' && (index < 2 || !char.IsLetter(path[index - 2]));
        }

        private static bool IsNativeVmlPathCommand(char value) =>
            value is 'm' or 't' or 'l' or 'r' or 'c' or 'v' or 'q' or 'x' or 'e';

        private static List<(double X, double Y)> ParseNativeVmlPathPairs(string segment, IReadOnlyDictionary<string, double> formulaValues) {
            var pairs = new List<(double X, double Y)>();
            IReadOnlyList<string> parts = TokenizeNativeVmlPathParts(segment, formulaValues);
            for (int i = 0; i < parts.Count; i += 2) {
                double x = ParseNativeVmlPathPart(parts[i], formulaValues);
                double y = i + 1 < parts.Count ? ParseNativeVmlPathPart(parts[i + 1], formulaValues) : 0D;
                pairs.Add((x, y));
            }

            return pairs;
        }

        private static double ParseNativeVmlPathPart(string value, IReadOnlyDictionary<string, double> formulaValues) =>
            formulaValues.TryGetValue(value, out double resolved)
                ? resolved
                : ParseNativeVmlDouble(value) ?? 0D;

        private static double ScaleNativeVmlPathX(double value, double coordWidth, double width) =>
            coordWidth > 0D ? value / coordWidth * width : value;

        private static double ScaleNativeVmlPathY(double value, double coordHeight, double height) =>
            coordHeight > 0D ? value / coordHeight * height : value;

        private static OfficeXmlNode GetNativeVmlChild(OfficeXmlNode element, string localName) {
            return element.Elements().FirstOrDefault(child =>
                child.NamespaceUri == "urn:schemas-microsoft-com:vml" &&
                child.LocalName.Equals(localName, StringComparison.OrdinalIgnoreCase));
        }

    }
}
