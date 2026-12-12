using OfficeIMO.Drawing;

using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Word {
    // Represents an image contained in a WordDocument and provides
    // functionality to insert and manipulate pictures.
    public partial class WordImage : WordElement {

        /// <summary>
        /// Initializes a new image from a file path.
        /// </summary>
        internal WordImage(WordDocument document, WordParagraph paragraph, string filePath, double? width, double? height, WordImageTextWrapping wrapImage = WordImageTextWrapping.InLineWithText, string description = "", OfficePresetShapeType? shape = null, WordImageCompressionQuality? compressionQuality = null) {
            FilePath = filePath;
            var fileName = System.IO.Path.GetFileName(filePath);
            using var imageStream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            shape ??= OfficePresetShapeType.Rectangle;
            compressionQuality ??= WordImageCompressionQuality.Print;
            AddImage(document, paragraph, imageStream, fileName, width, height, shape.Value, compressionQuality.Value, description, wrapImage);
        }

        /// <summary>
        /// Initializes a new image from a stream.
        /// </summary>
        internal WordImage(WordDocument document, WordParagraph paragraph, Stream imageStream, string fileName, double? width, double? height, WordImageTextWrapping wrapImage = WordImageTextWrapping.InLineWithText, string description = "", OfficePresetShapeType? shape = null, WordImageCompressionQuality? compressionQuality = null) {
            FilePath = fileName;
            shape ??= OfficePresetShapeType.Rectangle;
            compressionQuality ??= WordImageCompressionQuality.Print;
            AddImage(document, paragraph, imageStream, fileName, width, height, shape.Value, compressionQuality.Value, description, wrapImage);
        }

        /// <summary>
        /// Initializes a new image from a base64 string.
        /// </summary>
        internal WordImage(WordDocument document, WordParagraph paragraph, string base64String, string fileName, double? width, double? height, WordImageTextWrapping wrapImage = WordImageTextWrapping.InLineWithText, string description = "", OfficePresetShapeType? shape = null, WordImageCompressionQuality? compressionQuality = null) {
            FilePath = fileName;
            shape ??= OfficePresetShapeType.Rectangle;
            compressionQuality ??= WordImageCompressionQuality.Print;
            var bytes = OfficeBase64.FromBase64String(base64String);
            using var ms = new MemoryStream(bytes);
            AddImage(document, paragraph, ms, fileName, width, height, shape.Value, compressionQuality.Value, description, wrapImage);
        }

        /// <summary>
        /// Initializes an image linked to an external URI.
        /// </summary>
        internal WordImage(WordDocument document, WordParagraph paragraph, Uri externalUri, double width, double height, WordImageTextWrapping wrapImage = WordImageTextWrapping.InLineWithText, string description = "", OfficePresetShapeType? shape = null, WordImageCompressionQuality? compressionQuality = null)
            : this(document, paragraph, externalUri, width, height, wrapImage, description, shape, compressionQuality, allowFileUri: false) {
        }

        internal WordImage(WordDocument document, WordParagraph paragraph, Uri externalUri, double width, double height, WordImageTextWrapping wrapImage, string description, OfficePresetShapeType? shape, WordImageCompressionQuality? compressionQuality, bool allowFileUri) {
            ArgumentNullException.ThrowIfNull(externalUri);
            FilePath = externalUri.ToString();
            shape ??= OfficePresetShapeType.Rectangle;
            compressionQuality ??= WordImageCompressionQuality.Print;
            AddExternalImage(document, paragraph, externalUri, width, height, shape.Value, compressionQuality.Value, description, wrapImage, allowFileUri);
        }

        private const string PictureNamespace = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        private const string SvgNamespace = WordAlternateContentResolver.SvgNamespaceUri;

        internal static bool ContainsPicture(OfficeXmlNode drawing) => !ReadPicture(drawing).IsNone;

        private static OfficeXmlNode ReadPicture(OfficeXmlNode drawing) {
            OfficeXmlNode frame = drawing.Child(WordXml.Wp, "inline");
            if (frame.IsNone) frame = drawing.Child(WordXml.Wp, "anchor");
            return frame.Child(WordXml.A, "graphic").Child(WordXml.A, "graphicData").Child(WordXml.Pic, "pic");
        }

        private OfficeXmlNode CreateDrawing(WordParagraph paragraph, uint firstId, long width, long height, string imageName,
            string fileName, string relation, OfficePresetShapeType shape, WordImageCompressionQuality compression,
            string description, WordImageTextWrapping wrapping, bool external, string? svgRelationship) {
            OfficeXmlNode drawing = paragraph.ParagraphNode.CreateElement(WordXml.W, "drawing");
            bool inline = wrapping == WordImageTextWrapping.InLineWithText;
            OfficeXmlNode frame = Add(drawing, WordXml.Wp, inline ? "inline" : "anchor");
            frame.SetAttribute("distT", "0");
            frame.SetAttribute("distB", "0");
            frame.SetAttribute("distL", inline ? "0" : "114300");
            frame.SetAttribute("distR", inline ? "0" : "114300");
            if (inline) {
                WordXmlNodes.SetAttribute(frame, "wp14", WordXml.Wp14, "editId", "50D07946");
            } else {
                frame.SetAttribute("simplePos", "0");
                frame.SetAttribute("relativeHeight", "251658240");
                frame.SetAttribute("behindDoc", wrapping == WordImageTextWrapping.BehindText ? "1" : "0");
                frame.SetAttribute("locked", "0");
                frame.SetAttribute("layoutInCell", "1");
                frame.SetAttribute("allowOverlap", "1");
                WordXmlNodes.SetAttribute(frame, "wp14", WordXml.Wp14, "editId", "554B0A79");
                WordXmlNodes.SetAttribute(frame, "wp14", WordXml.Wp14, "anchorId", "7FB8C9EF");

                OfficeXmlNode point = Add(frame, WordXml.Wp, "simplePos");
                point.SetAttribute("x", "0");
                point.SetAttribute("y", "0");
                AddPosition(frame, "positionH", "column");
                AddPosition(frame, "positionV", "paragraph");
            }

            SetExtent(Add(frame, WordXml.Wp, "extent"), width, height);
            OfficeXmlNode effect = Add(frame, WordXml.Wp, "effectExtent");
            effect.SetAttribute("l", "0");
            effect.SetAttribute("t", "0");
            effect.SetAttribute("r", "0");
            effect.SetAttribute("b", "0");
            if (!inline) WordWrapTextImage.AppendWrap(frame, wrapping);

            WriteDrawingProperties(Add(frame, WordXml.Wp, "docPr"), firstId, imageName, description);
            OfficeXmlNode locks = Add(Add(frame, WordXml.Wp, "cNvGraphicFramePr"), WordXml.A, "graphicFrameLocks");
            if (!inline) locks.DeclareNamespace("a", locks.NamespaceUri);
            locks.SetAttribute("noChangeAspect", "1");
            AddGraphic(frame, checked(firstId + 1), width, height, fileName, relation, shape, compression,
                description, external, svgRelationship);
            if (!inline) {
                AddRelativeSize(frame, "sizeRelH", "pctWidth");
                AddRelativeSize(frame, "sizeRelV", "pctHeight");
            }
            return drawing;
        }

        private static void AddGraphic(OfficeXmlNode frame, uint id, long width, long height, string fileName,
            string relation, OfficePresetShapeType shape, WordImageCompressionQuality compression, string description,
            bool external, string? svgRelationship) {
            OfficeXmlNode data = Add(Add(frame, WordXml.A, "graphic"), WordXml.A, "graphicData");
            data.SetAttribute("uri", PictureNamespace);
            OfficeXmlNode picture = Add(data, WordXml.Pic, "pic");
            OfficeXmlNode nonVisual = Add(picture, WordXml.Pic, "nvPicPr");
            WriteDrawingProperties(Add(nonVisual, WordXml.Pic, "cNvPr"), id, fileName, description);
            Add(nonVisual, WordXml.Pic, "cNvPicPr");

            OfficeXmlNode fill = Add(picture, WordXml.Pic, "blipFill");
            OfficeXmlNode blip = Add(fill, WordXml.A, "blip");
            blip.SetAttribute("cstate", compression.ToOpenXmlToken());
            blip.SetAttribute(WordXml.R, external ? "link" : "embed", relation);
            OfficeXmlNode extensions = Add(blip, WordXml.A, "extLst");
            OfficeXmlNode dpiExtension = Add(extensions, WordXml.A, "ext");
            dpiExtension.SetAttribute("uri", UseLocalDpiExtension);
            OfficeXmlNode dpi = dpiExtension.Append(dpiExtension.CreateElement(WordXml.A14, "useLocalDpi", "a14"));
            dpi.DeclareNamespace("a14", WordXml.A14);
            dpi.SetAttribute("val", "0");

            string? svgId = svgRelationship ?? (OfficeImageReader.FromExtension(fileName) == OfficeImageFormat.Svg ? relation : null);
            if (svgId != null) {
                OfficeXmlNode extension = Add(extensions, WordXml.A, "ext");
                extension.SetAttribute("uri", OfficeIMO.Core.Internal.OfficeSvgPictureFallback.BlipExtensionUri);
                OfficeXmlNode svg = extension.Append(extension.CreateElement(SvgNamespace, "svgBlip", "asvg"));
                svg.SetAttribute(WordXml.R, "embed", svgId);
            }
            Add(Add(fill, WordXml.A, "stretch"), WordXml.A, "fillRect");

            OfficeXmlNode shapeProperties = Add(picture, WordXml.Pic, "spPr");
            OfficeXmlNode transform = Add(shapeProperties, WordXml.A, "xfrm");
            OfficeXmlNode offset = Add(transform, WordXml.A, "off");
            offset.SetAttribute("x", "0");
            offset.SetAttribute("y", "0");
            SetExtent(Add(transform, WordXml.A, "ext"), width, height);
            OfficeXmlNode preset = Add(shapeProperties, WordXml.A, "prstGeom");
            preset.SetAttribute("prst", shape.ToOpenXmlToken());
            Add(preset, WordXml.A, "avLst");
        }

        private static void WriteDrawingProperties(OfficeXmlNode properties, uint id, string name, string description) {
            properties.SetUInt32Attribute("id", id);
            properties.SetAttribute("name", name);
            properties.SetAttribute("descr", description);
        }

        private static void SetExtent(OfficeXmlNode extent, long width, long height) {
            extent.SetInt64Attribute("cx", width);
            extent.SetInt64Attribute("cy", height);
        }

        private static void AddPosition(OfficeXmlNode frame, string name, string relativeFrom) {
            OfficeXmlNode position = Add(frame, WordXml.Wp, name);
            position.SetAttribute("relativeFrom", relativeFrom);
            Add(position, WordXml.Wp, "posOffset").SetInnerText("0");
        }

        private static void AddRelativeSize(OfficeXmlNode frame, string name, string percentage) {
            OfficeXmlNode size = frame.Append(frame.CreateElement(WordXml.Wp14, name, "wp14"));
            size.SetAttribute("relativeFrom", "page");
            size.Append(size.CreateElement(WordXml.Wp14, percentage, "wp14")).SetInnerText("0");
        }
    }
}
