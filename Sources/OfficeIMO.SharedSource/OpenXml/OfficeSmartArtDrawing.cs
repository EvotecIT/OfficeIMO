using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.OpenXml.Internal {
    /// <summary>
    /// Reads the drawing Office stores beside the data of a SmartArt diagram (<c>dsp:drawing</c>) and turns it into a
    /// detached group of ordinary shapes, in the markup of the document that holds the diagram.
    /// </summary>
    /// <remarks>
    /// Office writes the stored drawing so that consumers without the SmartArt layout engine can draw the diagram as
    /// Office laid it out. Each format finds the parts and the frame itself and draws the group with its own shape renderer.
    /// </remarks>
    internal sealed partial class OfficeSmartArtDrawing {
        private const int MaximumShapes = 4096;
        private const int MaximumElements = 500_000;
        private const int MaximumDepth = 128;
        private const int D = OfficeXmlNamespaces.DrawingML;

        /// <summary>The namespace of the stored drawing and of the data model extension that names it.</summary>
        internal const string Namespace = "http://schemas.microsoft.com/office/drawing/2008/diagram";

        private const string WordGroupNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
        private const string WordShapeNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

        // The namespaces of groups and shapes. Only Word has two.
        private readonly int _groups, _shapes;
        private readonly bool _word;
        private IReadOnlyDictionary<string, OfficeIMO.OfficeColor>? _textColors;

        private OfficeSmartArtDrawing(int groups, int shapes, bool word = false) {
            _groups = groups;
            _shapes = shapes;
            _word = word;
        }

        /// <summary>Where the diagram is, in EMUs, and how it is turned in 60,000ths of a degree.</summary>
        internal readonly record struct Frame(long X, long Y, long Width, long Height, int Rotation = 0, bool FlipHorizontal = false, bool FlipVertical = false);

        /// <summary>The relationship that the diagram data names its stored drawing with, or null.</summary>
        internal static string? FindDrawingRelationship(XDocument data) =>
            (string?)data.Descendants().FirstOrDefault(element =>
                element.Name.LocalName == "dataModelExt" && element.Name.NamespaceName == Namespace)?.Attribute("relId");

        /// <summary>
        /// Builds a group of ordinary shapes from the shape tree of a stored drawing. Its colours are literal, and text
        /// that Office placed apart from its shape is a shape of its own.
        /// </summary>
        /// <param name="drawing">The stored drawing, whose text was checked against the diagram.</param>
        /// <param name="shapeTree">The shape tree <see cref="FindShapeTree"/> found.</param>
        /// <param name="markup">The namespace of the shapes: PresentationML or the drawings of a worksheet. <see cref="CreateWordGroup"/> writes those of Word.</param>
        /// <param name="name">The name of the diagram.</param>
        /// <param name="frame">The frame of the diagram.</param>
        /// <param name="colorScheme">The colour scheme of the theme.</param>
        /// <param name="colorMap">What the text and background colours stand for, or none.</param>
        /// <param name="textColors">The text colours of the shapes by their identifier, or none for those of the drawing (<see cref="ReadTextColors"/>).</param>
        internal static OfficeXmlTree CreateGroup(OfficeXmlTree drawing, int shapeTree, int markup, string name, Frame frame,
            OfficeXmlNode colorScheme, OfficeXmlNode colorMap, IReadOnlyDictionary<string, OfficeIMO.OfficeColor>? textColors = null) =>
            new OfficeSmartArtDrawing(markup, markup) { _textColors = textColors }.CreateGroup(drawing, shapeTree, "grpSp", name, frame, colorScheme, colorMap);

        /// <summary>
        /// Builds the group as <c>wpg:wgp</c>. All text is in rectangles of its own, still as DrawingML in a <c>txBody</c>
        /// element, which the caller replaces with the paragraphs of a Word text box.
        /// </summary>
        internal static OfficeXmlTree CreateWordGroup(OfficeXmlTree drawing, int shapeTree, Frame frame, OfficeXmlNode colorScheme,
            IReadOnlyDictionary<string, OfficeIMO.OfficeColor>? textColors = null) =>
            new OfficeSmartArtDrawing(drawing.Namespaces.GetId(WordGroupNamespace), drawing.Namespaces.GetId(WordShapeNamespace), word: true) { _textColors = textColors }
                .CreateGroup(drawing, shapeTree, "wgp", string.Empty, frame, colorScheme, default);

        private OfficeXmlTree CreateGroup(OfficeXmlTree drawing, int shapeTree, string element, string name, Frame frame,
            OfficeXmlNode colorScheme, OfficeXmlNode colorMap) {
            // The group is built in a tree of its own that shares the drawing's names, so copies need no mapping.
            OfficeXmlTree output = OfficeXmlTree.Create(drawing.Namespaces, _groups, element, 256);
            uint nextId = 1U;
            int transform = output.CreateElement(D, "xfrm");
            if (frame.Rotation != 0) output.SetAttribute(transform, OfficeXmlNamespaces.None, "rot", Format(frame.Rotation));
            if (frame.FlipHorizontal) output.SetAttribute(transform, OfficeXmlNamespaces.None, "flipH", "1");
            if (frame.FlipVertical) output.SetAttribute(transform, OfficeXmlNamespaces.None, "flipV", "1");
            AppendPoint(output, transform, "off", "x", frame.X, "y", frame.Y);
            AppendPoint(output, transform, "ext", "cx", frame.Width, "cy", frame.Height);
            AppendPoint(output, transform, "chOff", "x", 0L, "y", 0L);
            AppendPoint(output, transform, "chExt", "cx", frame.Width, "cy", frame.Height);
            FillGroup(output, output.Root, name, ref nextId, transform);
            int count = 0;
            AppendShapes(output, output.Root, drawing, shapeTree, new Colors(colorScheme, colorMap), ref nextId, ref count);
            RemoveFormattingWhitespace(output, output.Root);
            return output;
        }

        internal static void Validate(Stream stream, long maximumCharacters) {
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = maximumCharacters
            });
            int elements = 0;
            int shapes = 0;
            try {
                while (reader.Read()) {
                    if (reader.NodeType != XmlNodeType.Element) continue;
                    if (++elements > MaximumElements || reader.Depth + 1 > MaximumDepth)
                        throw new InvalidDataException("The SmartArt cached drawing exceeds the supported XML structure limits.");
                    if ((reader.LocalName is "sp" or "grpSp") && ++shapes > MaximumShapes)
                        throw new InvalidDataException("The SmartArt cached drawing exceeds the supported shape count.");
                }
            } catch (XmlException exception) {
                throw new InvalidDataException("The SmartArt cached drawing failed XML admission limits or parsing.", exception);
            }
        }

        /// <summary>The cached drawing as a tree of its own; a part without a root element reads as an empty tree.</summary>
        internal static OfficeXmlTree Parse(byte[] markup) =>
            markup.Length == 0
                ? OfficeXmlTree.Create(new OfficeXmlNamespaces.Table(), OfficeXmlNamespaces.None, "empty", 1)
                : OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());

        /// <summary>
        /// Removes whitespace-only text beside child elements, which formats the markup but isn't content, so a drawing
        /// read from indented bytes builds the same shapes as one read without formatting.
        /// </summary>
        private static void RemoveFormattingWhitespace(OfficeXmlTree tree, int element) {
            bool hasElements = false;
            for (int child = tree.FirstChildOf(element); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
                if (tree.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
                hasElements = true;
                RemoveFormattingWhitespace(tree, child);
            }
            if (!hasElements) return;
            for (int child = tree.FirstChildOf(element); child != OfficeXmlTree.NoNode;) {
                int next = tree.NextSiblingOf(child);
                if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Text && !tree.IsCData(child) && IsXmlWhitespace(tree.GetText(child))) tree.Remove(child);
                child = next;
            }
        }

        // The drawing root's first child element named spTree, in any namespace.
        internal static int FindShapeTree(OfficeXmlTree drawing) {
            if (drawing.Root == OfficeXmlTree.NoNode) return OfficeXmlTree.NoNode;
            for (int child = drawing.FirstChildOf(drawing.Root); child != OfficeXmlTree.NoNode; child = drawing.NextSiblingOf(child)) {
                if (drawing.KindOf(child) == OfficeXmlTreeNodeKind.Element && drawing.LocalNameOf(child) == "spTree") return child;
            }
            return OfficeXmlTree.NoNode;
        }

        private void AppendShapes(OfficeXmlTree output, int target, OfficeXmlTree drawing, int source, Colors colors,
            ref uint nextId, ref int count) {
            for (int child = drawing.FirstChildOf(source); child != OfficeXmlTree.NoNode; child = drawing.NextSiblingOf(child)) {
                if (drawing.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
                string localName = drawing.LocalNameOf(child);
                if (localName is "sp" or "grpSp" && ++count > MaximumShapes)
                    throw new InvalidDataException("The SmartArt cached drawing exceeds the supported shape count.");
                if (IsHidden(drawing, child)) continue;
                if (localName == "sp") {
                    AppendShape(output, target, drawing, child, colors, ref nextId);
                } else if (localName == "grpSp") {
                    int properties = FirstChildNamed(drawing, child, "grpSpPr");
                    int transform = properties == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : drawing.FindChild(properties, D, "xfrm");
                    int nested = output.CreateElement(_groups, "grpSp");
                    FillGroup(output, nested, string.Empty, ref nextId,
                        transform == OfficeXmlTree.NoNode ? output.CreateElement(D, "xfrm") : output.ImportElement(drawing, transform));
                    AppendShapes(output, nested, drawing, child, colors, ref nextId, ref count);
                    output.Append(target, nested);
                }
            }
        }

        private static bool IsHidden(OfficeXmlTree drawing, int shape) {
            int names = FirstChildNamed(drawing, shape, drawing.LocalNameOf(shape) == "grpSp" ? "nvGrpSpPr" : "nvSpPr");
            int properties = names == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : FirstChildNamed(drawing, names, "cNvPr");
            return properties != OfficeXmlTree.NoNode && new OfficeXmlNode(drawing, properties).BooleanAttribute("hidden") == true;
        }

        private void AppendShape(OfficeXmlTree output, int target, OfficeXmlTree drawing, int source, Colors colors,
            ref uint nextId) {
            int properties = FirstChildNamed(drawing, source, "spPr");
            int style = FirstChildNamed(drawing, source, "style");
            int text = FirstChildNamed(drawing, source, "txBody");
            int textTransform = FirstChildNamed(drawing, source, "txXfrm");
            OfficeXmlNode shapeTransform = properties == OfficeXmlTree.NoNode
                ? default
                : new OfficeXmlNode(drawing, properties).Child(D, "xfrm");
            // A text transform that only turns the text has the position and size of the shape. Ordinary shapes keep text off
            // their outline, which a diagram does not, so the text of all but rectangles has a rectangle of its own. In Word all text has.
            OfficeXmlNode preset = properties == OfficeXmlTree.NoNode ? default : new OfficeXmlNode(drawing, properties).Child(D, "prstGeom");
            bool separateText = text != OfficeXmlTree.NoNode && (_word ? ReadVisibleText(drawing, text, false).Trim().Length > 0 : textTransform != OfficeXmlTree.NoNode && (
                ReadLong(drawing, textTransform, shapeTransform, "off", "x") != (ReadInt64(shapeTransform.Child(D, "off"), "x") ?? 0L) ||
                ReadLong(drawing, textTransform, shapeTransform, "off", "y") != (ReadInt64(shapeTransform.Child(D, "off"), "y") ?? 0L) ||
                ReadLong(drawing, textTransform, shapeTransform, "ext", "cx") != (ReadInt64(shapeTransform.Child(D, "ext"), "cx") ?? 0L) ||
                ReadLong(drawing, textTransform, shapeTransform, "ext", "cy") != (ReadInt64(shapeTransform.Child(D, "ext"), "cy") ?? 0L) ||
                GetRotation(drawing, textTransform) % 21600000 != 0 ||
                // Last, so that a position that cannot be read is always found.
                preset.Attribute("prst") != "rect"));
            int shape = CreateShape(output, ref nextId);
            int shapeProperties = output.CreateElement(_shapes, "spPr");
            ImportChildren(output, shapeProperties, drawing, properties);
            output.Append(shape, shapeProperties);
            int shapeStyle = CloneStyle(output, drawing, source, style);
            if (shapeStyle != OfficeXmlTree.NoNode) output.Append(shape, shapeStyle);
            if (text != OfficeXmlTree.NoNode && !separateText && !_word) output.Append(shape, colors.WithTextColor(output, CloneTextBody(output, drawing, text), shapeStyle));
            output.Append(target, colors.Resolve(output, shape));
            if (!separateText) return;
            // The cached text rectangle (dsp:txXfrm) can differ from the shape, for example for the
            // label area of a chevron. Draw the text in its own unfilled rectangle at that position.
            int rectangle = output.CreateElement(D, "xfrm");
            // It turns with the shape, and by its own angle on top of that. A shape turned upside down turns its text around.
            int labelRotation = (int)(((ReadInt32(shapeTransform, "rot") ?? 0L) + GetRotation(drawing, textTransform)
                + (shapeTransform.BooleanAttribute("flipV") == true ? 10800000L : 0L)) % 21600000L);
            if (labelRotation != 0) output.SetAttribute(rectangle, OfficeXmlNamespaces.None, "rot", Format(labelRotation));
            AppendPoint(output, rectangle, "off", "x", ReadLong(drawing, textTransform, shapeTransform, "off", "x"), "y", ReadLong(drawing, textTransform, shapeTransform, "off", "y"));
            AppendPoint(output, rectangle, "ext", "cx", ReadLong(drawing, textTransform, shapeTransform, "ext", "cx"), "cy", ReadLong(drawing, textTransform, shapeTransform, "ext", "cy"));
            int label = CreateShape(output, ref nextId);
            int labelProperties = output.CreateElement(_shapes, "spPr");
            output.Append(labelProperties, rectangle);
            int geometry = output.CreateElement(D, "prstGeom");
            output.SetAttribute(geometry, OfficeXmlNamespaces.None, "prst", "rect");
            output.Append(geometry, output.CreateElement(D, "avLst"));
            output.Append(labelProperties, geometry);
            output.Append(labelProperties, output.CreateElement(D, "noFill"));
            int outline = output.CreateElement(D, "ln");
            output.Append(outline, output.CreateElement(D, "noFill"));
            output.Append(labelProperties, outline);
            output.Append(label, labelProperties);
            int labelStyle = CloneStyle(output, drawing, source, style);
            if (labelStyle != OfficeXmlTree.NoNode) output.Append(label, labelStyle);
            int body = CloneTextBody(output, drawing, text);
            // For Word the caller takes the colour from the style.
            output.Append(label, _word ? body : colors.WithTextColor(output, body, labelStyle));
            output.Append(target, colors.Resolve(output, label));
        }

        /// <summary>
        /// Resolves the theme colours of the detached shapes against the theme and colour map of the document,
        /// so that every renderer sees the same literal colours Office drew.
        /// </summary>
        private sealed class Colors {
            private readonly OfficeXmlNode _scheme;
            private readonly OfficeXmlNode _colorMap;

            internal Colors(OfficeXmlNode scheme, OfficeXmlNode colorMap) {
                _scheme = scheme;
                _colorMap = colorMap;
            }

            internal int Resolve(OfficeXmlTree output, int shape) {
                var found = new List<int>();
                CollectColors(output, shape, found);
                foreach (int color in found) {
                    int parent = output.ParentOf(color);
                    if (parent != OfficeXmlTree.NoNode && output.NamespaceOf(parent) == D
                        && output.LocalNameOf(parent) is "lnRef" or "fillRef" or "effectRef" or "fontRef") continue;
                    OfficeIMO.OfficeColor? resolved = OfficeXmlThemeColors.ResolveColor(new OfficeXmlNode(output, color), _scheme, colorMap: _colorMap);
                    if (resolved is not OfficeIMO.OfficeColor value) continue;
                    output.InsertBefore(parent, CreateLiteral(output, value), color);
                    output.Remove(color);
                }
                return shape;
            }

            internal static int CreateLiteral(OfficeXmlTree output, OfficeIMO.OfficeColor value) {
                int literal = output.CreateElement(D, "srgbClr");
                output.SetAttribute(literal, OfficeXmlNamespaces.None, "val", value.ToRgbHex());
                if (value.A < 255) {
                    int alpha = output.CreateElement(D, "alpha");
                    output.SetAttribute(alpha, OfficeXmlNamespaces.None, "val", Format((int)Math.Round(value.A * 100000D / 255D)));
                    output.Append(literal, alpha);
                }
                return literal;
            }

            // SmartArt text takes its colour from the style's font reference unless its run, paragraph or list level sets one.
            internal int WithTextColor(OfficeXmlTree output, int body, int style) {
                int fontReference = style == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : output.FindChild(style, D, "fontRef");
                int fontColor = OfficeXmlTree.NoNode;
                for (int child = fontReference == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : output.FirstChildOf(fontReference);
                     child != OfficeXmlTree.NoNode; child = output.NextSiblingOf(child)) {
                    if (IsColor(output, child)) {
                        fontColor = child;
                        break;
                    }
                }
                if (fontColor == OfficeXmlTree.NoNode) return body;
                var runProperties = new List<int>();
                foreach (int element in Descendants(output, body)) {
                    if (output.NamespaceOf(element) == D && output.LocalNameOf(element) is "rPr" or "endParaRPr") runProperties.Add(element);
                }
                foreach (int properties in runProperties) {
                    var run = new OfficeXmlNode(output, properties);
                    OfficeXmlNode paragraph = run.LocalName == "endParaRPr" ? run.Parent : run.Parent.Parent;
                    OfficeXmlNode paragraphProperties = paragraph.Child(D, "pPr");
                    long level = (paragraphProperties.Int32Attribute("lvl") ?? 0) + 1L;
                    if (HasFill(run) || HasFill(paragraphProperties.Child(D, "defRPr"))
                        || HasFill(new OfficeXmlNode(output, body).Child(D, "lstStyle").Child(D, "lvl" + Format(level) + "pPr").Child(D, "defRPr"))) continue;
                    int fill = output.CreateElement(D, "solidFill");
                    output.Append(fill, output.ImportElement(output, fontColor));
                    output.InsertBefore(properties, fill, output.FirstChildOf(properties));
                }
                return body;
            }

            private static bool HasFill(OfficeXmlNode properties) =>
                properties.Child(D, "solidFill").Exists || properties.Child(D, "noFill").Exists || properties.Child(D, "gradFill").Exists;

            private static void CollectColors(OfficeXmlTree tree, int element, List<int> found) {
                foreach (int node in Descendants(tree, element)) {
                    if (IsColor(tree, node)) found.Add(node);
                }
            }

            internal static bool IsColor(OfficeXmlTree tree, int node) =>
                tree.KindOf(node) == OfficeXmlTreeNodeKind.Element && tree.NamespaceOf(node) == D
                && tree.LocalNameOf(node) is "schemeClr" or "srgbClr" or "scrgbClr" or "hslClr" or "sysClr" or "prstClr";
        }

        // Fills a detached p:grpSp with its non-visual properties and group properties around a transform.
        private void FillGroup(OfficeXmlTree output, int group, string name, ref uint nextId, int transform) {
            int nonVisual = _word ? group : output.CreateElement(_groups, "nvGrpSpPr");
            int drawingProperties = output.CreateElement(_groups, "cNvPr");
            output.SetAttribute(drawingProperties, OfficeXmlNamespaces.None, "id", Format(nextId++));
            output.SetAttribute(drawingProperties, OfficeXmlNamespaces.None, "name", name);
            output.Append(nonVisual, drawingProperties);
            output.Append(nonVisual, output.CreateElement(_groups, "cNvGrpSpPr"));
            if (_groups == OfficeXmlNamespaces.PresentationML) output.Append(nonVisual, output.CreateElement(_groups, "nvPr"));
            if (!_word) output.Append(group, nonVisual);
            int properties = output.CreateElement(_groups, "grpSpPr");
            output.Append(properties, transform);
            output.Append(group, properties);
        }

        private int CreateShape(OfficeXmlTree output, ref uint nextId) {
            int shape = output.CreateElement(_shapes, _word ? "wsp" : "sp");
            int nonVisual = _word ? shape : output.CreateElement(_shapes, "nvSpPr");
            int drawingProperties = output.CreateElement(_shapes, "cNvPr");
            output.SetAttribute(drawingProperties, OfficeXmlNamespaces.None, "id", Format(nextId));
            output.SetAttribute(drawingProperties, OfficeXmlNamespaces.None, "name", "SmartArt shape " + Format(nextId++));
            output.Append(nonVisual, drawingProperties);
            output.Append(nonVisual, output.CreateElement(_shapes, "cNvSpPr"));
            if (_shapes == OfficeXmlNamespaces.PresentationML) output.Append(nonVisual, output.CreateElement(_shapes, "nvPr"));
            if (!_word) output.Append(shape, nonVisual);
            return shape;
        }

        // The style of a shape with the text colour that the colours of the diagram give it.
        private int CloneStyle(OfficeXmlTree output, OfficeXmlTree drawing, int shape, int style) {
            OfficeIMO.OfficeColor? textColor = _textColors != null && drawing.GetAttribute(shape, OfficeXmlNamespaces.None, "modelId") is { } id
                && _textColors.TryGetValue(id, out OfficeIMO.OfficeColor given) ? given : null;
            if (style == OfficeXmlTree.NoNode && textColor == null) return OfficeXmlTree.NoNode;
            int clone = output.CreateElement(_shapes, "style");
            ImportChildren(output, clone, drawing, style);
            if (textColor is not { } color) return clone;
            int font = output.FindChild(clone, D, "fontRef");
            if (font == OfficeXmlTree.NoNode) {
                font = output.CreateElement(D, "fontRef");
                output.SetAttribute(font, OfficeXmlNamespaces.None, "idx", "minor");
                output.Append(clone, font);
            }
            for (int child = output.FirstChildOf(font); child != OfficeXmlTree.NoNode;) {
                int next = output.NextSiblingOf(child);
                if (Colors.IsColor(output, child)) output.Remove(child);
                child = next;
            }
            output.Append(font, Colors.CreateLiteral(output, color));
            return clone;
        }

        /// <summary>Clones a cached text body, keeping text that a CDATA section splits within one a:t element.</summary>
        private int CloneTextBody(OfficeXmlTree output, OfficeXmlTree drawing, int source) {
            int body = output.CreateElement(_shapes, "txBody");
            ImportChildren(output, body, drawing, source);
            List<int> sourceTexts = Descendants(drawing, source).Where(node => IsDrawingText(drawing, node)).ToList();
            List<int> clonedTexts = Descendants(output, body).Where(node => IsDrawingText(output, node)).ToList();
            for (int index = 0; index < sourceTexts.Count && index < clonedTexts.Count; index++) {
                if (!HasCData(drawing, sourceTexts[index])) continue;
                // The copy holds every segment as ordinary text; one that reads differently from the source's text is
                // written anew, without the attributes the split one had.
                string value = ReadFullText(drawing, sourceTexts[index]);
                if (string.Equals(value, output.GetInnerText(clonedTexts[index]), StringComparison.Ordinal)) continue;
                int replacement = output.CreateElement(D, "t");
                if (value.Length > 0) output.Append(replacement, output.CreateText(value));
                output.InsertBefore(output.ParentOf(clonedTexts[index]), replacement, clonedTexts[index]);
                output.Remove(clonedTexts[index]);
            }
            return body;
        }

        // Copies the element children of a drawing element; text and comments between them are not content.
        private static void ImportChildren(OfficeXmlTree output, int target, OfficeXmlTree drawing, int source) {
            if (source == OfficeXmlTree.NoNode) return;
            for (int child = drawing.FirstChildOf(source); child != OfficeXmlTree.NoNode; child = drawing.NextSiblingOf(child)) {
                if (drawing.KindOf(child) == OfficeXmlTreeNodeKind.Element) output.Append(target, output.ImportElement(drawing, child));
            }
        }

        private static void AppendPoint(OfficeXmlTree output, int parent, string name, string first, long firstValue, string second, long secondValue) {
            int point = output.CreateElement(D, name);
            output.SetAttribute(point, OfficeXmlNamespaces.None, first, Format(firstValue));
            output.SetAttribute(point, OfficeXmlNamespaces.None, second, Format(secondValue));
            output.Append(parent, point);
        }

        /// <summary>The element descendants of an element in document order, the element itself excluded.</summary>
        private static List<int> Descendants(OfficeXmlTree tree, int element) {
            var result = new List<int>();
            var pending = new Stack<int>();
            for (int child = tree.LastChildOf(element); child != OfficeXmlTree.NoNode; child = tree.PreviousSiblingOf(child)) pending.Push(child);
            while (pending.Count > 0) {
                int node = pending.Pop();
                if (tree.KindOf(node) != OfficeXmlTreeNodeKind.Element) continue;
                result.Add(node);
                for (int child = tree.LastChildOf(node); child != OfficeXmlTree.NoNode; child = tree.PreviousSiblingOf(child)) pending.Push(child);
            }
            return result;
        }

        private static int FirstChildNamed(OfficeXmlTree tree, int parent, string localName) {
            for (int child = tree.FirstChildOf(parent); child != OfficeXmlTree.NoNode; child = tree.NextSiblingOf(child)) {
                if (tree.KindOf(child) == OfficeXmlTreeNodeKind.Element && tree.LocalNameOf(child) == localName) return child;
            }
            return OfficeXmlTree.NoNode;
        }

        private static bool IsDrawingText(OfficeXmlTree tree, int node) => tree.NamespaceOf(node) == D && tree.LocalNameOf(node) == "t";

        private static string Format(long value) => value.ToString(CultureInfo.InvariantCulture);

        private static string Format(uint value) => value.ToString(CultureInfo.InvariantCulture);

        private static string Format(int value) => value.ToString(CultureInfo.InvariantCulture);

        // Typed attribute values as the schema reads them: a value that isn't one is a format error, a missing one null.
        private static long? ReadInt64(OfficeXmlNode element, string localName) =>
            element.Attribute(localName) is { } value ? XmlConvert.ToInt64(value) : null;

        private static int? ReadInt32(OfficeXmlNode element, string localName) =>
            element.Attribute(localName) is { } value ? XmlConvert.ToInt32(value) : null;

        private static int GetRotation(OfficeXmlTree tree, int transform) =>
            transform != OfficeXmlTree.NoNode && int.TryParse(tree.GetAttribute(transform, OfficeXmlNamespaces.None, "rot"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int rotation)
                ? rotation : 0;

        private static long ReadLong(OfficeXmlTree tree, int transform, OfficeXmlNode inherited, string child, string attribute) {
            int element = transform == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : FirstChildNamed(tree, transform, child);
            string? value = element == OfficeXmlTree.NoNode ? inherited.Child(D, child).Attribute(attribute)
                : tree.GetAttribute(element, OfficeXmlNamespaces.None, attribute);
            return long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long result)
                ? result
                : throw new InvalidDataException("The SmartArt cached text rectangle is incomplete.");
        }

        /// <summary>
        /// Whether every shape says what the nodes it presents say now, and every node with text is in a shape. A diagram
        /// edited since it was drawn differs. Comparing a bag of words would lose the places of the nodes.
        /// </summary>
        internal static bool MatchesDiagramText(XDocument dataDocument, OfficeXmlTree drawing, int tree) =>
            MatchesDiagramText(dataDocument, drawing, tree, out _, singleNodes: false, changes: null);

        /// <summary>
        /// Whether every node with text has a shape, although <paramref name="changes"/> says which shapes show an older text.
        /// The lines of the new texts are the paragraphs of the nodes.
        /// </summary>
        internal static bool HasShapesForDiagramText(XDocument dataDocument, OfficeXmlTree drawing, int tree, out List<(int Shape, string Text)> changes) =>
            MatchesDiagramText(dataDocument, drawing, tree, out _, singleNodes: false, changes = new List<(int, string)>());

        /// <summary>
        /// Whether the text is current and every shape presents one node, which <paramref name="associations"/> gives for
        /// the points that present it. Text can then be written to the shapes.
        /// </summary>
        internal static bool MatchesDiagramText(XDocument dataDocument, OfficeXmlTree drawing, int tree,
            out Dictionary<string, string> associations) =>
            MatchesDiagramText(dataDocument, drawing, tree, out associations, singleNodes: true, changes: null);

        private static bool MatchesDiagramText(XDocument dataDocument, OfficeXmlTree drawing, int tree,
            out Dictionary<string, string> associations, bool singleNodes, List<(int Shape, string Text)>? changes) {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace dgm = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
            var nodes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var connected = new Dictionary<string, List<(int Order, string Node)>>(StringComparer.OrdinalIgnoreCase);
            associations = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (XElement point in dataDocument.Descendants(dgm + "pt")) {
                string? id = (string?)point.Attribute("modelId");
                if (string.IsNullOrEmpty(id)) return false;
                string type = (string?)point.Attribute("type") ?? "node";
                if (type is "node" or "asst") {
                    if (nodes.ContainsKey(id!)) return false;
                    nodes.Add(id!, ReadVisibleText(point.Element(dgm + "t"), a));
                } else if (type == "pres") {
                    string? source = (string?)point.Element(dgm + "prSet")?.Attribute("presAssocID");
                    if (!string.IsNullOrEmpty(source)) associations[id!] = source!;
                }
            }
            // The connections name the nodes a point presents, one below the other. Some producers write only them.
            foreach (XElement connection in dataDocument.Descendants(dgm + "cxn")
                .Where(item => (string?)item.Attribute("type") == "presOf")) {
                string? source = (string?)connection.Attribute("srcId");
                string? target = (string?)connection.Attribute("destId");
                if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(target)) return false;
                if (associations.TryGetValue(target!, out string? previous) && singleNodes &&
                    !string.Equals(previous, source, StringComparison.OrdinalIgnoreCase)) return false;
                associations[target!] = source!;
                if (!connected.TryGetValue(target!, out var sources)) connected.Add(target!, sources = new List<(int, string)>());
                int.TryParse((string?)connection.Attribute("destOrd"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int order);
                sources.Add((order, source!));
            }
            var missing = new HashSet<string>(nodes.Where(node => ComparableText(node.Value).Length > 0).Select(node => node.Key), StringComparer.OrdinalIgnoreCase);
            var empty = new List<(int Shape, string[] Nodes)>();
            foreach (int shape in Descendants(drawing, tree)) {
                if (drawing.LocalNameOf(shape) != "sp" || IsInExtension(drawing, shape, tree)) continue;
                int body = FirstChildNamed(drawing, shape, "txBody");
                string text = body == OfficeXmlTree.NoNode ? string.Empty : ReadVisibleText(drawing, body, false);
                string id = drawing.GetAttribute(shape, OfficeXmlNamespaces.None, "modelId") ?? string.Empty;
                string[] presented = nodes.ContainsKey(id) ? new[] { id }
                    : connected.TryGetValue(id, out var sources) ? sources.OrderBy(source => source.Order).Select(source => source.Node).Where(nodes.ContainsKey).ToArray()
                    : associations.TryGetValue(id, out string? associated) && nodes.ContainsKey(associated) ? new[] { associated } : Array.Empty<string>();
                // A shape without text, such as the background of a node, says nothing about the node.
                if (ComparableText(text).Length == 0) {
                    if (body != OfficeXmlTree.NoNode) empty.Add((shape, presented));
                    continue;
                }
                string expected = ComparableText(string.Join("\n", presented.Select(node => nodes[node])));
                // The data may have been read with or without the runs that hold only spaces.
                if (expected != ComparableText(text) && expected != ComparableText(ReadVisibleText(drawing, body, true))) {
                    // Text of no node is of one that is gone, and its shape with it.
                    if (changes == null || presented.Length == 0) return false;
                    changes.Add((shape, string.Join("\n", presented.Select(node => nodes[node]))));
                }
                missing.ExceptWith(presented);
            }
            // The nodes had no text when the drawing was made.
            foreach ((int shape, string[] presented) in empty) {
                if (changes == null || !presented.Any(missing.Contains)) continue;
                changes.Add((shape, string.Join("\n", presented.Select(node => nodes[node]))));
                missing.ExceptWith(presented);
            }
            return missing.Count == 0;
        }

        // Shapes in an extension list are not part of the drawing.
        private static bool IsInExtension(OfficeXmlTree drawing, int shape, int tree) {
            for (int parent = drawing.ParentOf(shape); parent != tree && parent != OfficeXmlTree.NoNode; parent = drawing.ParentOf(parent)) {
                if (drawing.LocalNameOf(parent) != "grpSp") return true;
            }
            return false;
        }

        // The drawing can end its lines elsewhere than the nodes do, with or without the space there. Every other space counts.
        private static string ComparableText(string text) =>
            string.Join(" ", text.Split('\n').Select(line => line.Trim()).Where(line => line.Length > 0));

        /// <summary>
        ///     Reads cached-drawing text from the drawing tree with the same result as
        ///     <see cref="ReadVisibleText(XElement?, XNamespace)" /> over a parsed copy, without serializing the shape.
        /// </summary>
        private static string ReadVisibleText(OfficeXmlTree drawing, int body, bool keepsSpaces) {
            var text = new System.Text.StringBuilder();
            bool firstParagraph = true;
            for (int paragraph = drawing.FirstChildOf(body); paragraph != OfficeXmlTree.NoNode; paragraph = drawing.NextSiblingOf(paragraph)) {
                if (!drawing.IsElement(paragraph, D, "p")) continue;
                if (!firstParagraph) text.Append('\n');
                firstParagraph = false;
                foreach (int item in Descendants(drawing, paragraph)) {
                    if (drawing.NamespaceOf(item) != D) continue;
                    switch (drawing.LocalNameOf(item)) {
                        case "br": text.Append('\n'); break;
                        case "tab": text.Append('\t'); break;
                        case "t": text.Append(keepsSpaces ? drawing.GetInnerText(item) : ParsedTextValue(drawing, item)); break;
                    }
                }
            }
            return text.ToString();
        }

        /// <summary>A parse without whitespace preservation drops whitespace-only text unless xml:space keeps it.</summary>
        private static string ParsedTextValue(OfficeXmlTree drawing, int textElement) {
            // A parse applies whitespace handling to each text node, and it always keeps CDATA content.
            if (HasCData(drawing, textElement)) return ReadFullText(drawing, textElement);
            string value = drawing.GetInnerText(textElement);
            if (value.Length == 0 || !IsXmlWhitespace(value)) return value;
            return PreservesWhitespace(drawing, textElement) ? value : string.Empty;
        }

        /// <summary>
        /// The text of a text element whose content a CDATA section splits, as a parse of the element reads it: every
        /// CDATA section and every other text node, except whitespace-only ones outside an <c>xml:space="preserve"</c> scope.
        /// </summary>
        private static string ReadFullText(OfficeXmlTree drawing, int textElement) {
            bool preserve = PreservesWhitespace(drawing, textElement);
            var text = new System.Text.StringBuilder();
            for (int child = drawing.FirstChildOf(textElement); child != OfficeXmlTree.NoNode; child = drawing.NextSiblingOf(child)) {
                if (drawing.KindOf(child) != OfficeXmlTreeNodeKind.Text) continue;
                string value = drawing.GetText(child);
                if (drawing.IsCData(child) || preserve || !IsXmlWhitespace(value)) text.Append(value);
            }
            return text.ToString();
        }

        private static bool HasCData(OfficeXmlTree drawing, int element) {
            for (int child = drawing.FirstChildOf(element); child != OfficeXmlTree.NoNode; child = drawing.NextSiblingOf(child)) {
                if (drawing.KindOf(child) == OfficeXmlTreeNodeKind.Text && drawing.IsCData(child)) return true;
            }
            return false;
        }

        private static bool IsXmlWhitespace(string value) {
            foreach (char character in value) {
                if (character != ' ' && character != '\t' && character != '\r' && character != '\n') return false;
            }
            return true;
        }

        private static bool PreservesWhitespace(OfficeXmlTree drawing, int element) {
            for (int scope = element; scope != OfficeXmlTree.NoNode; scope = drawing.ParentOf(scope)) {
                string? space = drawing.GetAttribute(scope, OfficeXmlNamespaces.Xml, "space");
                if (space == "preserve") return true;
                if (space == "default") return false;
            }
            return false;
        }

        private static string ReadVisibleText(XElement? body, XNamespace drawingNamespace) => body == null
            ? string.Empty
            : string.Join("\n", body.Elements(drawingNamespace + "p").Select(paragraph =>
                string.Concat(paragraph.Descendants().Where(item => item.Name == drawingNamespace + "t" ||
                    item.Name == drawingNamespace + "br" || item.Name == drawingNamespace + "tab")
                    .Select(item => item.Name.LocalName == "br" ? "\n" : item.Name.LocalName == "tab" ? "\t" : item.Value))));
    }
}
