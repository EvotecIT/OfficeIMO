using AngleSharp.Dom;
using System.Globalization;
using System.Text;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        // Glyph extents as fractions of the font size, used to keep warped letters inside their box.
        private const double WordArtAscent = 0.75D;
        private const double WordArtDescent = 0.2D;
        private const int WordArtCurveSamples = 48;

        /// <summary>Whether a text box is WordArt whose text follows a warp, which HTML text cannot draw.</summary>
        private static bool HasTextWarp(WordTextBox textBox) =>
            !textBox.DrawingNode.IsNone && textBox.TextWarp != WordTextWarp.None;

        /// <summary>
        /// Warped WordArt as inline SVG: the box text on a path in the shape of the warp, stretched along it as Word
        /// stretches it, with the WordArt fill, outline and shadow. The text stays text, so it can be selected and found.
        /// </summary>
        private static IElement? CreateWordArtDrawing(IDocument owner, WordTextBox textBox, string pathId, WordHtmlExportOptions options) {
            List<(WordParagraph Run, string Text)> segments = GetWordArtSegments(owner, textBox, options);
            if (segments.Count == 0) return null;
            string text = string.Concat(segments.Select(_ => _.Text));
            (double left, double top, double right, double bottom) = GetTextBoxInsets(textBox, vml: false);
            double width = textBox.Width.ToPoints() - left - right;
            double height = textBox.Height.ToPoints() - top - bottom;
            if (width <= 0D || height <= 0D) return null;

            List<OfficeXmlNode> sources = WordRunFormatting.EnumerateEffectiveRunPropertySources(segments[0].Run).ToList();
            double fontSize = GetWordArtFontSize(sources);

            WordTextWarp warp = textBox.TextWarp;
            List<(double X, double Y)> points = GetWarpBaseline(warp, width, height, fontSize);
            var pathData = new StringBuilder();
            double length = 0D;
            for (int i = 0; i < points.Count; i++) {
                pathData.Append(i == 0 ? "M" : " L").Append(FormatSvgNumber(points[i].X)).Append(',').Append(FormatSvgNumber(points[i].Y));
                if (i > 0) length += Math.Sqrt(Math.Pow(points[i].X - points[i - 1].X, 2) + Math.Pow(points[i].Y - points[i - 1].Y, 2));
            }

            IElement svg = CreateOutputSvgElement(owner, "svg");
            SetOutputAttribute(svg, "width", FormatPoints(width), "WordArt:width");
            SetOutputAttribute(svg, "height", FormatPoints(height), "WordArt:height");
            SetOutputAttribute(svg, "viewBox", "0 0 " + FormatSvgNumber(width) + " " + FormatSvgNumber(height), "WordArt:viewBox");
            SetOutputAttribute(svg, "role", "img", "WordArt:role");
            SetOutputAttribute(svg, "aria-label", text, "WordArt:label");
            var svgStyles = new List<string> { "display:block", "overflow:visible" };
            if (GetWordArtShadow(ReadRunProperty(sources, _ => _.Child(WordXml.W14, "shadow"))) is string shadow) svgStyles.Add("filter:" + shadow);
            SetOutputAttribute(svg, "style", string.Join(";", svgStyles), "WordArt:style");

            IElement definitions = svg.AppendChild(CreateOutputSvgElement(owner, "defs")) as IElement ?? throw new InvalidOperationException();
            IElement path = definitions.AppendChild(CreateOutputSvgElement(owner, "path")) as IElement ?? throw new InvalidOperationException();
            SetOutputAttribute(path, "id", pathId, "WordArt:path");
            SetOutputAttribute(path, "d", pathData.ToString(), "WordArt:path");

            IElement textElement = svg.AppendChild(CreateOutputSvgElement(owner, "text")) as IElement ?? throw new InvalidOperationException();
            SetOutputAttribute(textElement, "text-anchor", "middle", "WordArt:textPath");
            List<(string Name, string Value)> textFormatting = GetWordArtRunFormatting(sources, textBox.Document);
            var runFormatting = new List<List<(string Name, string Value)>>();
            foreach ((WordParagraph run, _) in segments) {
                runFormatting.Add(GetWordArtRunFormatting(WordRunFormatting.EnumerateEffectiveRunPropertySources(run).ToList(), textBox.Document));
            }
            // A run without a font of its own draws in the page's font, so when the runs' fonts differ each run names
            // its own and the text element names none for the others to inherit.
            if (runFormatting.Select(_ => _.FirstOrDefault(attribute => attribute.Name == "font-family").Value).Distinct(StringComparer.Ordinal).Skip(1).Any()) {
                textFormatting.RemoveAll(attribute => attribute.Name == "font-family");
            }
            // SVG's own defaults are left unwritten on the text element; spans state them when they differ from it.
            foreach ((string name, string value) in textFormatting) {
                if (value is not ("normal" or "none") || name == "fill") SetOutputAttribute(textElement, name, value, "WordArt:font");
            }

            IElement textPath = textElement.AppendChild(CreateOutputSvgElement(owner, "textPath")) as IElement ?? throw new InvalidOperationException();
            SetOutputAttribute(textPath, "href", "#" + pathId, "WordArt:textPath");
            SetOutputAttribute(textPath, "startOffset", "50%", "WordArt:textPath");
            SetOutputAttribute(textPath, "textLength", FormatSvgNumber(length * 0.98D), "WordArt:textPath");
            SetOutputAttribute(textPath, "lengthAdjust", "spacingAndGlyphs", "WordArt:textPath");

            // Runs formatted as the first one share the text element's formatting; the others are spans on the same path.
            var runs = new List<(string Text, List<(string Name, string Value)> Overrides)>();
            for (int index = 0; index < segments.Count; index++) {
                runs.Add((segments[index].Text, GetWordArtFormattingOverrides(textFormatting, runFormatting[index])));
            }
            if (runs.All(_ => _.Overrides.Count == 0)) {
                textPath.TextContent = text;
            } else {
                foreach ((string runText, List<(string Name, string Value)> overrides) in runs) {
                    IElement span = textPath.AppendChild(CreateOutputSvgElement(owner, "tspan")) as IElement ?? throw new InvalidOperationException();
                    foreach ((string name, string value) in overrides) SetOutputAttribute(span, name, value, "WordArt:font");
                    span.TextContent = runText;
                }
            }

            AddExportDiagnostic(options, "word-wordart-warp-approximation",
                warp is WordTextWarp.Inflate or WordTextWarp.Deflate or WordTextWarp.Triangle
                    ? "A WordArt warp that reshapes its letters is drawn with the text on a straight line in HTML."
                    : "A WordArt warp is drawn with the text along a path in HTML; its letters are not reshaped to the warp.",
                OfficeConversionLossKind.Approximation);
            return svg;
        }

        /// <summary>
        /// The box text as it runs along the warp, one segment per visible run. The path is a single line, so line
        /// breaks, tabs and paragraph ends become spaces.
        /// </summary>
        private static List<(WordParagraph Run, string Text)> GetWordArtSegments(IDocument owner, WordTextBox textBox, WordHtmlExportOptions options) {
            var segments = new List<(WordParagraph Run, string Text)>();
            var paragraph = new List<(WordParagraph Run, string Text)>();
            WordParagraph? previous = null;
            foreach (WordParagraph run in VisibleRuns(owner, ExpandedStoryRuns(textBox.Paragraphs), options)) {
                if (previous != null && !previous.ParagraphNode.Equals(run.ParagraphNode)) Flush();
                previous = run;
                string text = VisibleRunText(owner, run, options).Replace("\r\n", " ").Replace('\n', ' ').Replace('\r', ' ').Replace('\t', ' ').Replace('\u2028', ' ');
                if (text.Length > 0) paragraph.Add((run, text));
            }
            Flush();
            return segments;

            void Flush() {
                int first = paragraph.FindIndex(_ => _.Text.Trim().Length > 0);
                if (first >= 0) {
                    int last = paragraph.FindLastIndex(_ => _.Text.Trim().Length > 0);
                    if (segments.Count > 0) segments[segments.Count - 1] = (segments[segments.Count - 1].Run, segments[segments.Count - 1].Text + " ");
                    for (int i = first; i <= last; i++) {
                        string text = paragraph[i].Text;
                        if (i == first) text = text.TrimStart();
                        if (i == last) text = text.TrimEnd();
                        segments.Add((paragraph[i].Run, text));
                    }
                }
                paragraph.Clear();
            }
        }

        private static double GetWordArtFontSize(List<OfficeXmlNode> sources) =>
            ReadRunProperty(sources, _ => _.WChild("sz")).WVal() is string size &&
            double.TryParse(size, NumberStyles.Float, CultureInfo.InvariantCulture, out double halfPoints) && halfPoints > 0D
                ? halfPoints / 2D : 11D;

        /// <summary>A WordArt run's font, size, weight, style, fill and outline as SVG presentation attributes.</summary>
        private static List<(string Name, string Value)> GetWordArtRunFormatting(List<OfficeXmlNode> sources, WordDocument document) {
            var attributes = new List<(string Name, string Value)>();
            // An rFonts without a Latin font, as clearing a run's font leaves, does not hide the font a style gives it,
            // while a theme font selection does, ahead of any family name cached beside it.
            foreach (OfficeXmlNode properties in sources) {
                if (ResolveRunFonts(properties.WChild("rFonts"), document) is { Length: > 0 } family) {
                    attributes.Add(("font-family", family));
                    break;
                }
            }
            attributes.Add(("font-size", FormatSvgNumber(GetWordArtFontSize(sources))));
            attributes.Add(("font-weight", ReadRunProperty(sources, _ => _.WChild("b")) is { Exists: true } bold && bold.IsOn() ? "bold" : "normal"));
            attributes.Add(("font-style", ReadRunProperty(sources, _ => _.WChild("i")) is { Exists: true } italic && italic.IsOn() ? "italic" : "normal"));
            OfficeXmlNode textFill = ReadRunProperty(sources, _ => _.Child(WordXml.W14, "textFill"));
            string fill = textFill.Exists
                ? GetWordArtPaint(textFill, document) ?? "none"
                : WordConverterNodes.ResolveColorHex(ReadRunProperty(sources, _ => _.WChild("color")), document) is { } color && color != "auto"
                    ? "#" + color : "#000000";
            attributes.Add(("fill", fill));
            OfficeXmlNode outline = ReadRunProperty(sources, _ => _.Child(WordXml.W14, "textOutline"));
            if (outline.Exists && GetWordArtPaint(outline, document) is string stroke) {
                double strokeWidth = W14Int64(outline, "w") is long emus && emus > 0 ? emus / EmusPerPoint : DefaultStrokePoints;
                attributes.Add(("stroke", stroke));
                attributes.Add(("stroke-width", FormatSvgNumber(strokeWidth)));
            } else {
                attributes.Add(("stroke", "none"));
            }
            return attributes;
        }

        /// <summary>The attributes a run's span needs on top of the text element's to draw as the run does.</summary>
        private static List<(string Name, string Value)> GetWordArtFormattingOverrides(
            List<(string Name, string Value)> inherited, List<(string Name, string Value)> own) {
            var overrides = new List<(string Name, string Value)>();
            foreach ((string Name, string Value) attribute in own) {
                if (!inherited.Contains(attribute)) overrides.Add(attribute);
            }
            return overrides;
        }

        private static OfficeXmlNode ReadRunProperty(List<OfficeXmlNode> sources, Func<OfficeXmlNode, OfficeXmlNode> select) {
            foreach (OfficeXmlNode properties in sources) {
                OfficeXmlNode property = select(properties);
                if (property.Exists) return property;
            }
            return default;
        }

        /// <summary>
        /// The baseline of a warp in the box's text area, in points. Glyphs stand on the left of the direction of travel,
        /// so arches and circles run left to right over their top and the letters face outward.
        /// </summary>
        private static List<(double X, double Y)> GetWarpBaseline(WordTextWarp warp, double width, double height, double fontSize) {
            double ascent = fontSize * WordArtAscent, descent = fontSize * WordArtDescent;
            double rise = Math.Max(height - ascent - descent, 0D);
            switch (warp) {
                case WordTextWarp.ArchUp:
                case WordTextWarp.Button: {
                    double radiusX = Math.Max(width / 2D - ascent / 2D, width / 4D), radiusY = Math.Max(height - ascent, height / 2D);
                    return Sample(_ => (width / 2D - radiusX * Math.Cos(Math.PI * _), height - radiusY * Math.Sin(Math.PI * _)));
                }
                case WordTextWarp.ArchDown: {
                    double radiusX = width / 2D, radiusY = Math.Max(height - ascent - descent, height / 2D);
                    return Sample(_ => (width / 2D - radiusX * Math.Cos(Math.PI * _), ascent + radiusY * Math.Sin(Math.PI * _)));
                }
                case WordTextWarp.Circle: {
                    double radiusX = Math.Max(width / 2D - ascent, width / 4D), radiusY = Math.Max(height / 2D - ascent, height / 4D);
                    return Sample(_ => (width / 2D - radiusX * Math.Cos(2D * Math.PI * _), height / 2D - radiusY * Math.Sin(2D * Math.PI * _)));
                }
                case WordTextWarp.Wave: {
                    // Word's wave swings an eighth of the box height either way.
                    double amplitude = Math.Min(height / 8D, rise / 2D);
                    return Sample(_ => (width * _, (height + ascent - descent) / 2D - amplitude * Math.Sin(2D * Math.PI * _)));
                }
                case WordTextWarp.Chevron:
                    return new List<(double, double)> { (0D, height - descent), (width / 2D, height - descent - rise), (width, height - descent) };
                case WordTextWarp.SlantUp:
                    return new List<(double, double)> { (0D, height - descent), (width, height - descent - rise) };
                case WordTextWarp.SlantDown:
                    return new List<(double, double)> { (0D, ascent), (width, ascent + rise) };
                default: {
                    double baseline = (height + ascent - descent) / 2D;
                    return new List<(double, double)> { (0D, baseline), (width, baseline) };
                }
            }

            static List<(double X, double Y)> Sample(Func<double, (double X, double Y)> curve) {
                var points = new List<(double X, double Y)>(WordArtCurveSamples + 1);
                for (int i = 0; i <= WordArtCurveSamples; i++) points.Add(curve(i / (double)WordArtCurveSamples));
                return points;
            }
        }

        /// <summary>An SVG paint from a WordArt fill or outline: its solid color or a gradient's first stop, or null for none.</summary>
        private static string? GetWordArtPaint(OfficeXmlNode paint, WordDocument document) {
            if (paint.Child(WordXml.W14, "noFill").Exists) return null;
            OfficeXmlNode fill = paint.Child(WordXml.W14, "solidFill");
            if (fill.IsNone) fill = paint.Child(WordXml.W14, "gradFill").Child(WordXml.W14, "gsLst").Child(WordXml.W14, "gs");
            if (fill.IsNone) return null;
            if (W14Attribute(fill.Child(WordXml.W14, "srgbClr"), "val") is { Length: 6 } rgb) return "#" + rgb.ToLowerInvariant();
            if (W14Attribute(fill.Child(WordXml.W14, "schemeClr"), "val") is { Length: > 0 } scheme &&
                WordRunFormatting.ResolveThemeColorHex(scheme, null, null, document) is { Length: 6 } themed) {
                return "#" + themed.ToLowerInvariant();
            }
            return null;
        }

        /// <summary>A CSS drop shadow for a WordArt outer shadow: its offset, blur and color with its alpha.</summary>
        private static string? GetWordArtShadow(OfficeXmlNode shadow) {
            if (shadow.IsNone) return null;
            double distance = (W14Int64(shadow, "dist") ?? 0L) / EmusPerPoint;
            double blur = (W14Int64(shadow, "blurRad") ?? 0L) / EmusPerPoint;
            double direction = (W14Int64(shadow, "dir") ?? 0L) / 60000D * Math.PI / 180D;
            OfficeXmlNode color = shadow.Child(WordXml.W14, "srgbClr");
            string rgb = W14Attribute(color, "val") is { Length: 6 } value && value.All(Uri.IsHexDigit) ? value : "000000";
            // A w14 alpha is the color's transparency, unlike a DrawingML alpha, which is its opacity.
            double alpha = 1D - (W14Int64(color.Child(WordXml.W14, "alpha"), "val") ?? 0L) / 100000D;
            int red = int.Parse(rgb.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            int green = int.Parse(rgb.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            int blue = int.Parse(rgb.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            return string.Format(CultureInfo.InvariantCulture, "drop-shadow({0} {1} {2} rgba({3},{4},{5},{6}))",
                FormatPoints(distance * Math.Cos(direction)), FormatPoints(distance * Math.Sin(direction)), FormatPoints(blur),
                red, green, blue, FormatSvgNumber(Math.Max(alpha, 0D)));
        }

        private static string? W14Attribute(OfficeXmlNode node, string localName) {
            if (node.IsNone) return null;
            foreach (OfficeXmlAttribute attribute in node.Attributes()) {
                if (attribute.LocalName == localName && attribute.NamespaceUri == WordXml.W14) return attribute.Value;
            }
            return null;
        }

        private static long? W14Int64(OfficeXmlNode node, string localName) =>
            long.TryParse(W14Attribute(node, localName), NumberStyles.Integer, CultureInfo.InvariantCulture, out long value) ? value : null;

        private static string FormatSvgNumber(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);
    }
}
