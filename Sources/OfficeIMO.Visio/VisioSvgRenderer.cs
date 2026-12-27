using System.Globalization;
using System.Text;
using System.Xml;
using OfficeIMO.Drawing;
using Color = OfficeIMO.OfficeColor;


namespace OfficeIMO.Visio {
    internal static partial class VisioSvgRenderer {
        private const string SvgNamespace = "http://www.w3.org/2000/svg";

        public static string Render(VisioPage page, VisioSvgRenderSettings options, VisioRenderLayerVisibility layerVisibility) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (options.PixelsPerInch <= 0D || double.IsNaN(options.PixelsPerInch) || double.IsInfinity(options.PixelsPerInch)) {
                throw new ArgumentOutOfRangeException(nameof(options), "PixelsPerInch must be a finite positive number.");
            }

            VisioRenderProjection projection = VisioRenderProjection.Create(page, options.PixelsPerInch);
            double logicalWidth = projection.WidthInches * projection.PhysicalDensity;
            double logicalHeight = projection.HeightInches * projection.PhysicalDensity;
            double surfaceWidth = Math.Ceiling(logicalWidth);
            double surfaceHeight = Math.Ceiling(logicalHeight);

            StringBuilder builder = new();
            XmlWriterSettings settings = new() {
                OmitXmlDeclaration = !options.IncludeXmlDeclaration,
                Indent = true
            };

            using (XmlWriter writer = XmlWriter.Create(new Utf8StringWriter(builder), settings)) {
                writer.WriteStartDocument();
                writer.WriteStartElement("svg", SvgNamespace);
                writer.WriteNumberAttribute("width", surfaceWidth);
                writer.WriteNumberAttribute("height", surfaceHeight);
                writer.WriteViewBoxAttribute(0D, 0D, logicalWidth, logicalHeight);
                writer.WriteAttributeString("role", "img");
                writer.WriteAttributeString("aria-label", string.IsNullOrWhiteSpace(page.Name) ? "OfficeIMO Visio page" : page.Name);
                WriteEmbeddedFonts(writer, options.Fonts, options.CancellationToken);

                if (options.BackgroundColor.HasValue && options.BackgroundColor.Value.A > 0) {
                    writer.WriteStartElement("rect", SvgNamespace);
                    writer.WriteNumberAttribute("x", 0D);
                    writer.WriteNumberAttribute("y", 0D);
                    writer.WriteNumberAttribute("width", logicalWidth);
                    writer.WriteNumberAttribute("height", logicalHeight);
                    OfficeSvgFormatting.WriteColorAttribute(writer, "fill", options.BackgroundColor.Value);
                    writer.WriteEndElement();
                }

                writer.WriteStartElement("g", SvgNamespace);
                writer.WriteAttributeString("data-officeimo-visio-page", page.Name);

                int foreignImageIndex = 0;
                foreach (VisioPage contentPage in VisioBackgroundComposition.Resolve(page, options.CancellationToken, options.ImageDiagnostics, options.ImageDiagnosticSource)) {
                    bool background = !ReferenceEquals(contentPage, page);
                    if (background) {
                        writer.WriteStartElement("g", SvgNamespace);
                        writer.WriteAttributeString("data-officeimo-visio-background", contentPage.Name);
                    }
                    var contentProjection = VisioRenderProjection.CreateForContent(contentPage, page, options.PixelsPerInch);
                    var contentVisibility = background ? new VisioRenderLayerVisibility(contentPage, options.LayerMode) : layerVisibility;
                    var textStyles = new VisioNativeTextStyleResolver(contentPage.OwnerDocument, options.CancellationToken, options.ImageDiagnostics, options.ImageDiagnosticSource);
                    VisioRenderLabelLayout? labelLayout = options.ResolveConnectorLabelOverlaps
                        ? VisioRenderLabelLayout.Create(contentPage, contentVisibility) : null;
                    foreach ((VisioShape? shape, VisioConnector? connector) in contentPage.InDrawingOrder()) {
                        options.CancellationToken.ThrowIfCancellationRequested();
                        if (shape != null) WriteShape(writer, contentPage, shape, options, contentProjection, textStyles, contentVisibility, ref foreignImageIndex);
                        else if (connector != null && contentVisibility.IsVisible(connector)) WriteConnector(writer, contentPage, connector, options, contentProjection, labelLayout, textStyles);
                    }
                    if (background) writer.WriteEndElement();
                }

                writer.WriteEndElement();
                writer.WriteEndElement();
                writer.WriteEndDocument();
            }

            options.CancellationToken.ThrowIfCancellationRequested();
            return builder.ToString();
        }

        private static void WriteEmbeddedFonts(
            XmlWriter writer,
            OfficeFontFaceCollection fonts,
            System.Threading.CancellationToken cancellationToken) {
            if (fonts == null || fonts.Faces.Count == 0) return;
            var css = new StringBuilder();
            foreach (OfficeFontFace face in fonts.Faces) {
                cancellationToken.ThrowIfCancellationRequested();
                css.Append("@font-face{font-family:\"")
                    .Append(EscapeCssString(face.FamilyName))
                    .Append("\";src:url(data:font/ttf;base64,")
                    .Append(Convert.ToBase64String(face.Bytes))
                    .Append(") format(\"truetype\");font-weight:")
                    .Append((face.Style & OfficeFontStyle.Bold) == OfficeFontStyle.Bold ? "700" : "400")
                    .Append(";font-style:")
                    .Append((face.Style & OfficeFontStyle.Italic) == OfficeFontStyle.Italic ? "italic" : "normal")
                    .Append(";}");
            }

            writer.WriteStartElement("defs", SvgNamespace);
            writer.WriteStartElement("style", SvgNamespace);
            writer.WriteAttributeString("type", "text/css");
            writer.WriteString(css.ToString());
            writer.WriteEndElement();
            writer.WriteEndElement();
        }

        private static string EscapeCssString(string value) =>
            value.Replace("\\", "\\\\").Replace("\"", "\\\"");

        private sealed class Utf8StringWriter : StringWriter {
            internal Utf8StringWriter(StringBuilder builder) : base(builder, CultureInfo.InvariantCulture) {
            }

            public override Encoding Encoding => Encoding.UTF8;
        }

        private static void WriteShape(XmlWriter writer, VisioPage page, VisioShape shape, VisioSvgRenderSettings options, VisioRenderProjection projection, VisioNativeTextStyleResolver textStyles, VisioRenderLayerVisibility layerVisibility, ref int foreignImageIndex) {
            options.CancellationToken.ThrowIfCancellationRequested();
            if (!layerVisibility.IsVisible(shape)) {
                foreach (VisioShape child in shape.Children) {
                    WriteShape(writer, page, child, options, projection, textStyles, layerVisibility, ref foreignImageIndex);
                }
                return;
            }
            VisioNativeShapeTransform transform;
            try {
                transform = VisioNativeShapeTransform.Create(shape, options.ImageDiagnostics, options.ImageDiagnosticSource);
            } catch (Exception exception) when (exception is ArgumentException || exception is InvalidDataException) {
                VisioNativeShapeTransform.ReportInvalid(shape, options.ImageDiagnostics, options.ImageDiagnosticSource, exception);
                return;
            }
            writer.WriteStartElement("g", SvgNamespace);
            writer.WriteAttributeString("data-visio-shape-id", shape.Id);
            if (!string.IsNullOrWhiteSpace(shape.NameU)) {
                writer.WriteAttributeString("data-visio-nameu", shape.NameU);
            }

            (bool visible, bool overMembers) = VisioLineRendering.GetGroupDisplay(shape);
            if (visible && !overMembers) WriteShapeContent(writer, page, shape, options, projection, textStyles, transform, ref foreignImageIndex);
            foreach (VisioShape child in shape.Children) {
                options.CancellationToken.ThrowIfCancellationRequested();
                WriteShape(writer, page, child, options, projection, textStyles, layerVisibility, ref foreignImageIndex);
            }
            if (visible && overMembers) WriteShapeContent(writer, page, shape, options, projection, textStyles, transform, ref foreignImageIndex);

            writer.WriteEndElement();
        }

        private static void WriteShapeContent(XmlWriter writer, VisioPage page, VisioShape shape, VisioSvgRenderSettings options, VisioRenderProjection projection, VisioNativeTextStyleResolver textStyles, VisioNativeShapeTransform transform, ref int foreignImageIndex) {
            bool foreign = VisioForeignImage.IsForeign(shape);
            if (foreign) {
                if (VisioForeignImage.TryGetProjection(shape, page, projection.GeometryDensity, options.ImageDiagnostics, options.ImageDiagnosticSource, out OfficeImageProjection imageProjection)) {
                    byte[] image = VisioForeignImage.Encode(shape, options.ImageCodec, options.ImageDiagnostics, options.ImageDiagnosticSource, out string contentType, options.CancellationToken);
                    OfficeSvgImageRenderer.WriteImage(writer, SvgNamespace,
                        OfficeSvgImageRenderer.CreateDataUri(contentType, image),
                        imageProjection.Translate(0, projection.ContentOffsetY), preserveAspectRatio: "none",
                        writeAdditionalAttributes: imageWriter => imageWriter.WriteAttributeString("data-officeimo-foreign-image", "true"),
                        clipPathId: "visio-foreign-clip-" + (++foreignImageIndex).ToString(CultureInfo.InvariantCulture));
                }
            } else {
                if (shape.Shadow != null) {
                    OfficePoint Map((double X, double Y) point) {
                        OfficePoint pagePoint = transform.PagePoint(point.X, point.Y);
                        (double x, double y) = ToSvg(page, pagePoint.X, pagePoint.Y, projection);
                        return new OfficePoint(x, y);
                    }
                    WriteShadow(writer, page, shape.Id, VisioShadowOutlines.Create(shape, projection.DrawingToPhysical, options.InheritedGeometry),
                        Map, Map((shape.LocPinXInches, shape.LocPinYInches)), projection);
                }
                WriteShapeGeometry(writer, page, shape, projection, options.InheritedGeometry);
                if (transform.HasReflection && VisioShapeGeometry.ResolveRenderKind(shape) == "database"
                    && !VisioShapeGeometry.TryGetRenderClosedPaths(shape, options.InheritedGeometry, out _))
                    VisioNativeShapeTransform.ReportArtwork(shape, options.ImageDiagnostics, options.ImageDiagnosticSource);
            }

            if (!foreign && options.RenderStencilArtwork) {
                bool preview = WritePackagePreviewArtwork(writer, page, shape, options, projection);
                if (!preview) {
                    WriteStencilArtwork(writer, page, shape, projection);
                }
                if (transform.HasReflection && (preview || !string.IsNullOrEmpty(VisioStencilArtwork.GetKey(shape))))
                    VisioNativeShapeTransform.ReportArtwork(shape, options.ImageDiagnostics, options.ImageDiagnosticSource);
            }

            if (options.RenderText && VisioTextFramePlacement.ShowsText(shape)) {
                WriteShapeText(writer, page, shape, projection, options, textStyles, transform);
            }
        }


    }
}
