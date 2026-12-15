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
        /// Whether a run holds text or a line break of its own as well as a text box. Its content then goes through the
        /// converter's segment path in child order, because the run's text includes the box's.
        /// </summary>
        private static bool HasOwnTextBesideTextBox(WordParagraph run, OfficeXmlNode runNode, IReadOnlyList<OfficeXmlNode>? visibleChildren) {
            if (runNode.IsNone) return false;
            IEnumerable<OfficeXmlNode> children = visibleChildren ?? runNode.Elements();
            bool hasText = false, hasGraphic = false;
            foreach (OfficeXmlNode child in children) {
                if (child.IsW("t") || child.IsW("tab") || child.IsW("sym") || child.IsW("br") || child.IsW("cr")) hasText = true;
                else if (child.IsW("drawing") || child.IsW("pict") || child.Is(WordXml.Mc, "AlternateContent")) hasGraphic = true;
            }
            return hasText && hasGraphic && run.GetTextBoxes().Any();
        }

        /// <summary>Whether the run artifact the converter was handed holds this text box.</summary>
        private static bool HostsTextBox(OfficeXmlNode artifactElement, WordTextBox textBox) {
            OfficeXmlNode host = textBox.DrawingNode.IsNone ? textBox.VmlTextBoxNode : textBox.DrawingNode;
            return !host.IsNone && (host.Equals(artifactElement) || host.Ancestors().Any(ancestor => ancestor.Equals(artifactElement)));
        }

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
                if (fill != OfficeColor.Transparent) styles.Add("background-color:#" + fill.ToRgbHex().ToLowerInvariant());

                OfficeColor stroke = shape.StrokeColor;
                if (vml && stroke == OfficeColor.Transparent && string.IsNullOrEmpty(shape.VmlShapeNode.Attribute("strokecolor"))) {
                    stroke = OfficeColor.FromRgb(0, 0, 0);
                }
                double strokeWidth = shape.StrokeWeight?.ToPoints() ?? 0D;
                if (strokeWidth <= 0D) strokeWidth = DefaultStrokePoints;
                if (stroke != OfficeColor.Transparent && !(vml && shape.Stroked == false)) {
                    styles.Add($"border:{FormatPoints(strokeWidth)} solid #{stroke.ToRgbHex().ToLowerInvariant()}");
                }
            }

            (double left, double top, double right, double bottom) = GetTextBoxInsets(textBox, vml);
            styles.Add($"padding:{FormatPoints(top)} {FormatPoints(right)} {FormatPoints(bottom)} {FormatPoints(left)}");

            string? justify = GetTextBoxVerticalAnchor(textBox, vml) switch {
                "ctr" or "middle" or "middle-center" => "center",
                "b" or "bottom" or "bottom-center" => "flex-end",
                _ => null,
            };
            if (justify != null) {
                styles.Add("display:flex");
                styles.Add("flex-direction:column");
                styles.Add("justify-content:" + justify);
            }

            if (!vml && !textBox.AnchorNode.IsNone) {
                WordImageTextWrapping? wrap;
                try {
                    wrap = textBox.WrapText;
                } catch (InvalidOperationException) {
                    wrap = null;
                }
                List<string>? layout = GetFloatingLayoutStyles(textBox.AnchorNode, wrap, width * EmusPerPoint, occurrence, document);
                // A box that anchors its text to the middle or bottom keeps its flex display; only the margins apply.
                if (layout != null) styles.AddRange(justify == null ? layout : layout.Where(style => style != "display:block"));
            }
            return styles;
        }

        private static (double Left, double Top, double Right, double Bottom) GetTextBoxInsets(WordTextBox textBox, bool vml) {
            double left = DefaultTextBoxSideInsetPoints, top = DefaultTextBoxEndInsetPoints;
            double right = DefaultTextBoxSideInsetPoints, bottom = DefaultTextBoxEndInsetPoints;
            if (!vml) {
                OfficeXmlNode body = textBox.BodyPropertiesNode;
                left = Inset("lIns", left);
                top = Inset("tIns", top);
                right = Inset("rIns", right);
                bottom = Inset("bIns", bottom);

                double Inset(string name, double fallback) =>
                    body.Int64Attribute(name) is long emus && emus >= 0 ? emus / EmusPerPoint : fallback;
            } else if (textBox.VmlTextBoxNode.Attribute("inset") is { Length: > 0 } inset) {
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
