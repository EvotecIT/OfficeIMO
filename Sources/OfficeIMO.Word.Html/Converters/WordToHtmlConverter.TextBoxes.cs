using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private const double EmusPerPoint = 12700D;
        // Word's default text box insets: a tenth of an inch at the sides, a twentieth at the top and bottom.
        private const double DefaultTextBoxSideInsetPoints = 7.2D;
        private const double DefaultTextBoxEndInsetPoints = 3.6D;
        // An outline without a width is drawn at Word's default line, and a VML shape draws a black one unless it says otherwise.
        private const double DefaultStrokePoints = 0.75D;

        /// <summary>Whether an element may hold only phrasing content, so a text box's block cannot go inside it.</summary>
        private static bool IsPhrasingOnlyElement(AngleSharp.Dom.IElement element) =>
            element.LocalName is "p" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6";

        /// <summary>Whether a text box is anchored (positioned against the page or paragraph) rather than inline in a line of text.</summary>
        private static bool IsAnchoredTextBox(WordTextBox textBox) {
            if (!textBox.DrawingNode.IsNone) return !textBox.AnchorNode.IsNone;
            string? position = GetVmlStyleValue(textBox.VmlShapeNode, "position");
            return string.Equals(position, "absolute", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Whether a run holds text, a tab, a hyphen control or a line break of its own as well as a text box, shape, shape
        /// group or diagram, or a diagram beside another drawing. Its content then goes through the converter's segment path in child order, because the run's
        /// text includes the box's.
        /// </summary>
        private static bool HasOwnTextBesideDrawing(WordParagraph run, OfficeXmlNode runNode, IReadOnlyList<OfficeXmlNode>? visibleChildren) {
            if (runNode.IsNone) return false;
            IEnumerable<OfficeXmlNode> children = visibleChildren ?? (IEnumerable<OfficeXmlNode>)runNode.Elements();
            bool hasText = false;
            int graphics = 0;
            foreach (OfficeXmlNode child in children) {
                if (child.IsW("t") || child.IsW("tab") || child.IsW("ptab") || child.IsW("sym") || child.IsW("br") || child.IsW("cr") ||
                    child.IsW("noBreakHyphen") || child.IsW("softHyphen")) hasText = true;
                else if (child.IsW("drawing") || child.IsW("pict") || child.Is(WordXml.Mc, "AlternateContent")) graphics++;
            }
            bool hasDiagram = graphics > 0 && run.EffectiveRunContentNodes().Any(WordSmartArt.IsDiagram);
            return hasDiagram && graphics > 1 || hasText && graphics > 0 && (hasDiagram || run.GetTextBoxes().Any() || run.EnumerateShapes().Any() || run.IsShapeGroup);
        }

        /// <summary>Whether the run artifact the converter was handed holds this text box.</summary>
        private static bool HostsTextBox(OfficeXmlNode artifactElement, WordTextBox textBox) =>
            HostsDrawing(artifactElement, textBox.DrawingNode.IsNone ? textBox.VmlTextBoxNode : textBox.DrawingNode);

        /// <summary>Whether the run artifact the converter was handed is, or holds, a drawing's element.</summary>
        private static bool HostsDrawing(OfficeXmlNode artifactElement, OfficeXmlNode host) =>
            !host.IsNone && (host.Equals(artifactElement) || host.Ancestors().Any(ancestor => ancestor.Equals(artifactElement)));

        /// <summary>
        /// The CSS for a text box's own frame (its size, fill, outline, text insets and vertical text anchoring)
        /// followed by where it stands: anchored boxes float or take their own line as floating pictures do.
        /// </summary>
        private static List<string> GetTextBoxStyles(WordTextBox textBox, WordDocument document) {
            var styles = new List<string>();
            bool vml = textBox.DrawingNode.IsNone;
            OfficeXmlNode occurrence = vml ? textBox.VmlShapeNode : textBox.DrawingNode;
            OfficeXmlNode run = occurrence.AncestorOrSelf(WordXml.W, "r");
            OfficeXmlNode paragraph = run.AncestorOrSelf(WordXml.W, "p");
            WordShape? shape = occurrence.IsNone || run.IsNone || paragraph.IsNone
                ? null : WordConverterNodes.CreateShape(document, paragraph, run, occurrence);

            // Word's extent includes the insets, so the box is sized as a border box.
            styles.Add("box-sizing:border-box");
            double width = shape?.Width.ToPoints() ?? 0D;
            double height = shape?.Height.ToPoints() ?? 0D;
            if (width > 0D) styles.Add("width:" + FormatPoints(width));
            // Text that outgrows a fixed box stays readable rather than clipped.
            if (height > 0D) styles.Add("min-height:" + FormatPoints(height));

            if (shape != null) {
                OfficeColor fill = shape.FillColor;
                // A VML box with its fill turned off keeps its color for when the fill is turned back on.
                bool fillOff = vml && shape.VmlShapeNode.Attribute("filled") is "f" or "false" or "0" or "off";
                if (fill != OfficeColor.Transparent && !fillOff) styles.Add("background-color:" + fill.ToCssColor());

                OfficeColor stroke = shape.StrokeColor;
                if (vml && stroke == OfficeColor.Transparent && string.IsNullOrEmpty(shape.VmlShapeNode.Attribute("strokecolor"))) {
                    stroke = OfficeColor.FromRgb(0, 0, 0);
                }
                double strokeWidth = shape.StrokeWidth?.ToPoints() ?? 0D;
                if (strokeWidth <= 0D) strokeWidth = DefaultStrokePoints;
                if (stroke != OfficeColor.Transparent && !(vml && shape.Stroked == false)) {
                    styles.Add($"border:{FormatPoints(strokeWidth)} solid {stroke.ToCssColor()}");
                }
            }

            bool flexLayout = AddTextFrameStyles(styles, GetTextBoxInsets(textBox, vml), GetTextBoxVerticalAnchor(textBox, vml));

            if (!vml && !textBox.AnchorNode.IsNone) {
                WordTextWrapping? wrap;
                try {
                    wrap = textBox.WrapText;
                } catch (InvalidOperationException) {
                    wrap = null;
                }
                List<string>? layout = GetFloatingLayoutStyles(textBox.AnchorNode, wrap, width * EmusPerPoint, occurrence, document);
                // A box that anchors its text to the middle or bottom keeps its flex display; only the margins apply.
                if (layout != null) styles.AddRange(!flexLayout ? layout : layout.Where(style => style != "display:block"));
            }
            // A rotated box turns with its text, as a rotated shape does.
            double rotation = shape == null ? 0D : vml ? shape.Rotation ?? 0D : WordShapeDrawing.GetDrawingRotation(shape.DrawingShapeNode);
            if (rotation != 0D) styles.Add("transform:rotate(" + rotation.ToString("0.##", CultureInfo.InvariantCulture) + "deg)");
            return styles;
        }

        private static (double Left, double Top, double Right, double Bottom) GetTextBoxInsets(WordTextBox textBox, bool vml) {
            if (!vml) return GetBodyInsets(textBox.BodyPropertiesNode);
            double left = DefaultTextBoxSideInsetPoints, top = DefaultTextBoxEndInsetPoints;
            double right = DefaultTextBoxSideInsetPoints, bottom = DefaultTextBoxEndInsetPoints;
            if (textBox.VmlTextBoxNode.Attribute("inset") is { Length: > 0 } inset) {
                string[] parts = inset.Split(',');
                left = Part(0, left);
                top = Part(1, top);
                right = Part(2, right);
                bottom = Part(3, bottom);

                double Part(int index, double fallback) {
                    if (index >= parts.Length || string.IsNullOrWhiteSpace(parts[index])) return fallback;
                    return TryParseVmlLengthPoints(parts[index], out double points) && points >= 0D ? points : fallback;
                }
            }
            return (left, top, right, bottom);
        }

        /// <summary>The text insets a DrawingML shape's body properties give, in points, with Word's defaults.</summary>
        private static (double Left, double Top, double Right, double Bottom) GetBodyInsets(OfficeXmlNode body) {
            return (Inset("lIns", DefaultTextBoxSideInsetPoints), Inset("tIns", DefaultTextBoxEndInsetPoints),
                Inset("rIns", DefaultTextBoxSideInsetPoints), Inset("bIns", DefaultTextBoxEndInsetPoints));

            double Inset(string name, double fallback) =>
                body.Int64Attribute(name) is long emus && emus >= 0 ? emus / EmusPerPoint : fallback;
        }

        /// <summary>
        /// The CSS that sets a text frame's insets and lays its text at the top, middle or bottom. True when the frame
        /// uses a flex layout to place its text at the middle or bottom.
        /// </summary>
        private static bool AddTextFrameStyles(List<string> styles, (double Left, double Top, double Right, double Bottom) insets, string? anchor) {
            styles.Add($"padding:{FormatPoints(insets.Top)} {FormatPoints(insets.Right)} {FormatPoints(insets.Bottom)} {FormatPoints(insets.Left)}");
            string? justify = anchor switch {
                "ctr" or "middle" or "middle-center" => "center",
                "b" or "bottom" or "bottom-center" => "flex-end",
                _ => null,
            };
            if (justify != null) {
                styles.Add("display:flex");
                styles.Add("flex-direction:column");
                styles.Add("justify-content:" + justify);
            }
            return justify != null;
        }

        private static string? GetTextBoxVerticalAnchor(WordTextBox textBox, bool vml) =>
            vml ? GetVmlStyleValue(textBox.VmlShapeNode, "v-text-anchor") : textBox.BodyPropertiesNode.Attribute("anchor");

        private static string? GetVmlStyleValue(OfficeXmlNode shape, string name) {
            string? style = shape.Attribute("style");
            if (string.IsNullOrEmpty(style)) return null;
            foreach (string declaration in style!.Split(';')) {
                int colon = declaration.IndexOf(':');
                if (colon <= 0) continue;
                if (string.Equals(declaration.Substring(0, colon).Trim(), name, StringComparison.OrdinalIgnoreCase)) {
                    return declaration.Substring(colon + 1).Trim();
                }
            }
            return null;
        }

        private static bool TryParseVmlLengthPoints(string text, out double points) {
            points = 0D;
            string value = text.Trim();
            // A bare VML number is in EMUs.
            if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double emus)) {
                points = emus / EmusPerPoint;
                return true;
            }
            if (!OfficeLength.TryParse(value, out OfficeLength length)) return false;
            points = length.ToPoints();
            return true;
        }

        private static string FormatPoints(double points) =>
            points.ToString("0.##", CultureInfo.InvariantCulture) + "pt";
    }
}
