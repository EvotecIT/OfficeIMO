using AngleSharp.Dom;
using OfficeIMO.Drawing;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// A Word shape as an SVG image of its geometry, fill and outline, at its size and rotation, floated beside the
        /// text as a floating picture is when it is anchored. Null, with a diagnostic, when it cannot be drawn.
        /// </summary>
        private static IElement? CreateShapeImage(IDocument owner, WordShape shape, WordHtmlExportOptions options,
            ref long embeddedImageBytes, WordDocument document) {
            OfficeDrawing? drawing = WordShapeDrawing.CreateShapeDrawing(shape);
            IElement? image = drawing == null ? null
                : CreateDrawingImage(owner, () => drawing, options, ref embeddedImageBytes, "shape", "WordShape");
            if (drawing == null || image == null) {
                AddExportDiagnostic(options, "word-shape-omitted",
                    "A Word shape was not drawn in HTML because its geometry has no shared form or nothing of it is visible.",
                    OfficeConversionLossKind.Omission);
                return null;
            }

            bool vml = !shape.VmlShapeNode.IsNone;
            OfficeXmlNode drawingNode = shape.ShapeDrawingNode;
            SetOutputAttribute(image, "alt", (vml ? shape.Description : GetDrawingDescription(drawingNode)) ?? string.Empty, "WordShape:alt");
            SetOutputAttribute(image, "width", FormatPixels(drawing.Width), "WordShape:width");
            SetOutputAttribute(image, "height", FormatPixels(drawing.Height), "WordShape:height");

            var styles = new List<string>();
            double rotation = vml ? shape.Rotation ?? 0D : WordShapeDrawing.GetDrawingRotation(shape.DrawingShapeNode);
            if (rotation != 0D) styles.Add("transform:rotate(" + rotation.ToString("0.##", CultureInfo.InvariantCulture) + "deg)");
            // The drawing is padded for its outline; where the shape sits is decided by the shape's own width.
            if (!vml && GetDrawingFloatStyles(drawingNode, shape.Width.ToPoints(), document) is { } placement) styles.AddRange(placement);
            if (styles.Count > 0) SetOutputAttribute(image, "style", string.Join(";", styles), "WordShape:style");

            AddExportDiagnostic(options, "word-shape-rendered-as-image",
                "A Word shape is represented by a static SVG image; its editable geometry is not preserved in HTML.",
                OfficeConversionLossKind.Approximation);
            return image;
        }

        /// <summary>The float or own-line placement an anchored drawing's wrapping gives it, or null when it stays in the flow.</summary>
        private static List<string>? GetDrawingFloatStyles(OfficeXmlNode drawing, double widthPoints, WordDocument document) {
            OfficeXmlNode anchor = drawing.Child(WordXml.Wp, "anchor");
            if (anchor.IsNone) return null;
            return GetFloatingLayoutStyles(anchor, WordWrapTextImage.Read(drawing), widthPoints * EmusPerPoint, drawing, document);
        }

        private static string? GetDrawingDescription(OfficeXmlNode drawing) {
            OfficeXmlNode frame = drawing.Child(WordXml.Wp, "anchor");
            if (frame.IsNone) frame = drawing.Child(WordXml.Wp, "inline");
            string? description = frame.Child(WordXml.Wp, "docPr").Attribute("descr");
            return string.IsNullOrWhiteSpace(description) ? null : description;
        }

        /// <summary>
        /// Whether a run holds a drawing at all, so the text box, shape and group checks are skipped for ordinary text.
        /// A run whose visible children were split from another is checked in full.
        /// </summary>
        private static bool HasGraphicContent(WordParagraph run) {
            if (run.VisibleRunSourceChildNodes() != null) return true;
            foreach (OfficeXmlNode child in run.RunNode().Elements()) {
                if (child.IsW("drawing") || child.IsW("pict") || child.IsW("object") || child.Is(WordXml.Mc, "AlternateContent")) return true;
            }
            return false;
        }

        private static string FormatPixels(double points) =>
            Math.Round(points * 96D / 72D).ToString(CultureInfo.InvariantCulture);
    }
}
