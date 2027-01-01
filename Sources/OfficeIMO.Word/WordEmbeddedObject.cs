using System.Globalization;
using System.Security;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents an embedded object, such as a spreadsheet or PDF file, within a <see cref="WordDocument"/>.
    /// </summary>
    public sealed class WordEmbeddedObject {
        private const string PreviewImageContentType = "image/png";
        private readonly WordDocument _document;
        private readonly OfficeXmlNode _run;
        private readonly WordParagraph? _authoringParagraph;

        /// <summary>Gets the paragraph containing the embedded object.</summary>
        public WordParagraph Paragraph => _authoringParagraph ?? _document.RunView(_run.Ancestor(WordXml.W, "p"), _run);

        /// <summary>
        /// Initializes a new instance of the <see cref="WordEmbeddedObject"/> class and
        /// inserts it into the specified <see cref="WordParagraph"/>.
        /// </summary>
        /// <param name="wordParagraph">Paragraph that will host the embedded object.</param>
        /// <param name="wordDocument">Parent <see cref="WordDocument"/>.</param>
        /// <param name="fileName">Path to the file to embed.</param>
        /// <param name="fileImage">Path to the icon representing the embedded object.</param>
        /// <param name="description">Description for the embedded object.</param>
        /// <param name="width">Physical icon width; defaults to 64.8 points.</param>
        /// <param name="height">Physical icon height; defaults to 64.8 points.</param>
        internal WordEmbeddedObject(WordParagraph wordParagraph, WordDocument wordDocument, string fileName, string fileImage, string description, global::OfficeIMO.OfficeLength? width = null, global::OfficeIMO.OfficeLength? height = null) {
            _document = wordDocument;
            _authoringParagraph = wordParagraph;
            width ??= global::OfficeIMO.OfficeLength.Points(64.8);
            height ??= global::OfficeIMO.OfficeLength.Points(64.8);
            _run = InsertObject(wordParagraph, fileName, fileImage, width.Value.ToPoints(), height.Value.ToPoints());
        }

        /// <summary>
        /// Initializes a new instance for unit tests or internal scenarios using specified options.
        /// </summary>
        /// <param name="wordParagraph">Paragraph that will host the object.</param>
        /// <param name="wordDocument">Parent document.</param>
        /// <param name="fileName">File to embed.</param>
        /// <param name="options">Options controlling icon and dimensions.</param>
        internal WordEmbeddedObject(WordParagraph wordParagraph, WordDocument wordDocument, string fileName, WordEmbeddedObjectOptions options) {
            _document = wordDocument;
            _authoringParagraph = wordParagraph;
            options ??= WordEmbeddedObjectOptions.Icon();

            string? iconPath = options.IconPath;
            if (string.IsNullOrEmpty(iconPath)) {
                throw new ArgumentException("An icon path must be provided for embedded objects on this platform.", nameof(options));
            }

            _run = InsertObject(wordParagraph, fileName, iconPath!, options.Width.ToPoints(), options.Height.ToPoints());
        }

        /// <summary>Wraps an existing <c>w:r</c> that holds an embedded object.</summary>
        internal WordEmbeddedObject(WordDocument wordDocument, OfficeXmlNode run) {
            _document = wordDocument;
            _run = run;
        }

        private static (string contentType, string programId) GetObjectInfo(string fileName) {
            string extension = System.IO.Path.GetExtension(fileName).ToLowerInvariant();
            return extension switch {
                ".xlsx" => ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "Excel.Sheet.12"),
                ".xls" => ("application/vnd.ms-excel", "Excel.Sheet.8"),
                ".docx" => ("application/vnd.openxmlformats-officedocument.wordprocessingml.document", "Word.Document.12"),
                ".doc" => ("application/msword", "Word.Document.8"),
                ".pptx" => ("application/vnd.openxmlformats-officedocument.presentationml.presentation", "PowerPoint.Show.12"),
                ".ppt" => ("application/vnd.ms-powerpoint", "PowerPoint.Show.8"),
                ".pdf" => ("application/pdf", "AcroExch.Document.DC"),
                ".html" => ("text/html", "htmlfile"),
                ".htm" => ("text/html", "htmlfile"),
                ".rtf" => ("application/rtf", "Word.RTF.8"),
                _ => ("application/octet-stream", "Package")
            };
        }

        /// <summary>Stores the preview image and the file in the story part that holds the paragraph and appends the object run.</summary>
        private OfficeXmlNode InsertObject(WordParagraph paragraph, string fileName, string fileImage, double width, double height) {
            OfficeXmlNode paragraphNode = paragraph.ParagraphNode;
            WordPartView owner = WordPackageView.PartContaining(_document, paragraphNode)
                ?? throw new InvalidOperationException("The paragraph is not part of a document story.");

            string imageId;
            using (FileStream stream = new FileStream(fileImage, FileMode.Open, FileAccess.Read, FileShare.Read)) {
                imageId = owner.AddImagePart(PreviewImageContentType, stream);
            }
            (string contentType, string programId) = GetObjectInfo(fileName);
            string packageId = owner.AddEmbeddedPackagePart(contentType, File.ReadAllBytes(fileName));

            string shapeId = WordDrawingIdAllocator.ReserveObjectShape(_document);
            OfficeXmlNode last = paragraphNode.LastChild;
            OfficeXmlNode before = last.LocalName == "extLst" ? last : OfficeXmlNode.None;
            OfficeXmlNode run;
            if (paragraphNode.Tree is { } tree) {
                run = paragraphNode.InsertBefore(CreateObjectRun(paragraphNode, tree, shapeId, imageId, packageId, programId, width, height), before);
            } else {
                byte[] markup = Encoding.UTF8.GetBytes(CreateObjectRunMarkup(shapeId, imageId, packageId, programId, width, height));
                OfficeXmlTree fragment = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
                run = paragraphNode.InsertFragment(fragment, before, before.Exists ? before.PreviousSibling : last);
            }
            paragraph.MarkInlineEdit(run);
            return run;
        }

        private static OfficeXmlNode CreateObjectRun(OfficeXmlNode paragraph, OfficeXmlTree tree, string shapeId, string imageId, string packageId,
            string programId, double width, double height) {
            const int W = OfficeXmlNamespaces.WordprocessingML;
            const int V = OfficeXmlNamespaces.Vml;
            const int O = OfficeXmlNamespaces.VmlOffice;
            OfficeXmlNode run = paragraph.CreateElement(W, "r");
            OfficeXmlNode objectNode = Add(run, W, "object", (W, "dxaOrig", "15962"), (W, "dyaOrig", "21179"));
            tree.SetAttribute(objectNode.Node, "http://schemas.microsoft.com/office/word/2010/wordml", "anchorId", "3C42CF0C", "w14");

            AppendPictureShapeType(objectNode);
            OfficeXmlNode shape = Add(objectNode, V, "shape", (0, "id", shapeId), (0, "style", ObjectStyle(width, height)),
                (O, "ole", "false"), (0, "type", "#_x0000_t75"));
            Add(shape, V, "imagedata", (O, "title", ""), (OfficeXmlNamespaces.Relationships, "id", imageId));
            Add(objectNode, O, "OLEObject", (0, "Type", "Embed"), (0, "ProgID", programId), (0, "ShapeID", shapeId),
                (0, "DrawAspect", "Content"), (0, "ObjectID", NewObjectId()),
                (OfficeXmlNamespaces.Relationships, "id", packageId));
            return run;
        }

        /// <summary>Appends the VML shape type that picture shapes refer to as <c>#_x0000_t75</c>.</summary>
        private static void AppendPictureShapeType(OfficeXmlNode parent) {
            const int V = OfficeXmlNamespaces.Vml;
            const int O = OfficeXmlNamespaces.VmlOffice;
            OfficeXmlNode shapeType = Add(parent, V, "shapetype", (0, "id", "_x0000_t75"), (0, "coordsize", "21600,21600"),
                (0, "filled", "false"), (0, "stroked", "false"), (O, "spt", "75"), (O, "preferrelative", "true"),
                (0, "path", "m@4@5l@4@11@9@11@9@5xe"));
            Add(shapeType, V, "stroke", (0, "joinstyle", "miter"));
            OfficeXmlNode formulas = Add(shapeType, V, "formulas");
            foreach (string equation in ShapeTypeFormulas) Add(formulas, V, "f", (0, "eqn", equation));
            Add(shapeType, V, "path", (0, "gradientshapeok", "true"), (O, "connecttype", "rect"), (O, "extrusionok", "false"));
            Add(shapeType, O, "lock", (V, "ext", "edit"), (0, "aspectratio", "true"));
        }

        /// <summary>
        /// Writes the picture of a list bullet the way Word does and returns its <c>v:imagedata</c>. Word refuses the
        /// whole document when <c>o:bullet</c> is missing, and draws the bullet at the size of its text multiplied by the
        /// shape size divided by the size of the picture itself.
        /// </summary>
        internal static OfficeXmlNode AppendPictureBulletShape(OfficeXmlNode pictureBullet, int pictureId, string relationshipId, double widthPoints, double heightPoints) {
            OfficeXmlNode picture = Add(pictureBullet, OfficeXmlNamespaces.WordprocessingML, "pict");
            AppendPictureShapeType(picture);
            OfficeXmlNode shape = Add(picture, OfficeXmlNamespaces.Vml, "shape",
                (0, "id", "_x0000_i" + (1025L + pictureId).ToString(CultureInfo.InvariantCulture)), (0, "type", "#_x0000_t75"),
                (0, "style", ObjectStyle(widthPoints, heightPoints)), (OfficeXmlNamespaces.VmlOffice, "bullet", "t"));
            return Add(shape, OfficeXmlNamespaces.Vml, "imagedata", (OfficeXmlNamespaces.Relationships, "id", relationshipId),
                (OfficeXmlNamespaces.VmlOffice, "title", ""));
        }

        private static OfficeXmlNode Add(OfficeXmlNode parent, int namespaceId, string name, params (int Namespace, string Name, string Value)[] attributes) {
            OfficeXmlNode child = parent.Append(parent.CreateElement(namespaceId, name));
            foreach ((int ns, string attribute, string value) in attributes) child.SetAttribute(ns, attribute, value);
            return child;
        }

        /// <summary>The id of the shape that an <c>o:OLEObject</c> or <c>w:control</c> names, or null for other elements.</summary>
        internal static string? ShapeIdOf(OfficeXmlNode element) =>
            element.Is(OfficeXmlNamespaces.VmlOffice, "OLEObject") ? element.Attribute("ShapeID")
            : element.Is(WordXml.W, "control") ? element.Attribute(WordXml.W, "shapeid") : null;

        /// <summary>Gives a copied <c>o:OLEObject</c> or <c>w:control</c> and its shape ids of their own, and returns the shape's.</summary>
        internal static string AssignNewIds(WordDocument document, OfficeXmlNode element) {
            string? previous = ShapeIdOf(element);
            string id = WordDrawingIdAllocator.ReserveObjectShape(document);
            foreach (OfficeXmlNode shape in element.Parent.Children().ToList()) {
                if (shape.Attribute("id") == previous) shape.SetAttribute("id", id);
            }
            if (element.LocalName == "OLEObject") {
                element.SetAttribute("ShapeID", id);
                element.SetAttribute("ObjectID", NewObjectId());
            } else {
                element.SetAttribute(WordXml.W, "shapeid", id);
            }
            return id;
        }

        // An OLE object id is an underscore and a number up to Int32.MaxValue.
        private static string NewObjectId() =>
            "_" + (Guid.NewGuid().GetHashCode() & int.MaxValue).ToString(CultureInfo.InvariantCulture);

        private static string ObjectStyle(double width, double height) =>
            "width:" + OfficeRoundTripText.Format(width, CultureInfo.InvariantCulture) + "pt;height:" +
            OfficeRoundTripText.Format(height, CultureInfo.InvariantCulture) + "pt";

        private static string CreateObjectRunMarkup(string shapeId, string imageId, string packageId, string programId, double width, double height) {
            string style = ObjectStyle(width, height);
            var xml = new StringBuilder(2048);
            xml.Append("<w:r xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\" xmlns:v=\"urn:schemas-microsoft-com:vml\"")
                .Append(" xmlns:o=\"urn:schemas-microsoft-com:office:office\"")
                .Append(" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">")
                .Append("<w:object w:dxaOrig=\"15962\" w:dyaOrig=\"21179\" w14:anchorId=\"3C42CF0C\">")
                .Append("<v:shapetype id=\"_x0000_t75\" coordsize=\"21600,21600\" filled=\"false\" stroked=\"false\" o:spt=\"75\"")
                .Append(" o:preferrelative=\"true\" path=\"m@4@5l@4@11@9@11@9@5xe\"><v:stroke joinstyle=\"miter\" /><v:formulas>");
            foreach (string equation in ShapeTypeFormulas) xml.Append("<v:f eqn=\"").Append(equation).Append("\" />");
            xml.Append("</v:formulas><v:path gradientshapeok=\"true\" o:connecttype=\"rect\" o:extrusionok=\"false\" />")
                .Append("<o:lock v:ext=\"edit\" aspectratio=\"true\" /></v:shapetype>")
                .Append("<v:shape id=\"").Append(shapeId).Append("\" style=\"").Append(style).Append("\" o:ole=\"false\" type=\"#_x0000_t75\">")
                .Append("<v:imagedata o:title=\"\" r:id=\"").Append(SecurityElement.Escape(imageId)).Append("\" /></v:shape>")
                .Append("<o:OLEObject Type=\"Embed\" ProgID=\"").Append(SecurityElement.Escape(programId))
                .Append("\" ShapeID=\"").Append(shapeId).Append("\" DrawAspect=\"Content\" ObjectID=\"").Append(NewObjectId())
                .Append("\" r:id=\"").Append(SecurityElement.Escape(packageId)).Append("\" /></w:object></w:r>");
            return xml.ToString();
        }

        private static readonly string[] ShapeTypeFormulas = {
            "if lineDrawn pixelLineWidth 0", "sum @0 1 0", "sum 0 0 @1", "prod @2 1 2", "prod @3 21600 pixelWidth",
            "prod @3 21600 pixelHeight", "sum @0 0 1", "prod @6 1 2", "prod @7 21600 pixelWidth", "sum @8 21600 0",
            "prod @7 21600 pixelHeight", "sum @10 21600 0"
        };
    }
}
