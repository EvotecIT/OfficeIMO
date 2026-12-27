using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Drawings read from the slide's XML tree in the document package.
    /// </summary>
    public partial class PowerPointSlide {
        /// <summary>The slide's tree while it belongs to the presentation.</summary>
        internal OfficeXmlTree? PackageTree => RemovedFromPackage ? null : OwnerDocument.GetPackageXml(PackagePartName);

        /// <summary>The slide's part in the presentation package.</summary>
        internal PowerPointPartRef PartRef {
            get {
                if (RemovedFromPackage) {
                    if (RetainsClearedPackageContent) return default;
                    throw new InvalidOperationException("The slide is no longer part of the presentation.");
                }
                return PowerPointPartRef.Package(OwnerDocument, PackagePartName);
            }
        }

        // Whether the shapes were loaded from the package tree, so new shapes can be added there.
        private bool _shapesFromPackage;

        internal bool HasMaterializedPackageShapes => _shapesFromPackage && _shapes.Count != 0;

        /// <summary>
        /// The slide's shape tree when shapes can be added to it in the package: the slide works on the package, its
        /// shapes were read from there, and the document can be edited that way.
        /// </summary>
        private bool TryGetEditablePackageShapeTree(out OfficeXmlTree slide, out int tree) {
            slide = null!;
            tree = OfficeXmlTree.NoNode;
            if (!OwnerDocument.CanEditPackage) return false;
            EnsureShapesLoaded();
            if (!_shapesFromPackage || PackageTree is not { } package) return false;
            int data = package.FindChild(package.Root, OfficeXmlNamespaces.PresentationML, "cSld");
            tree = data == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : package.FindChild(data, OfficeXmlNamespaces.PresentationML, "spTree");
            slide = package;
            return tree != OfficeXmlTree.NoNode;
        }

        // Inactive compatibility branches are saved too, so their drawing IDs must be reserved.
        private bool TryGetPackageMaxShapeId(out uint maxId) {
            maxId = 1;
            if (!_shapesFromPackage || PackageTree is not { } slide) return false;
            int data = slide.FindChild(slide.Root, OfficeXmlNamespaces.PresentationML, "cSld");
            int tree = data == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : slide.FindChild(data, OfficeXmlNamespaces.PresentationML, "spTree");
            if (tree == OfficeXmlTree.NoNode) return true;
            var pending = new Stack<int>();
            pending.Push(tree);
            while (pending.Count > 0) {
                for (int child = slide.FirstChildOf(pending.Pop()); child != OfficeXmlTree.NoNode; child = slide.NextSiblingOf(child)) {
                    if (slide.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
                    if (slide.LocalNameOf(child) == "extLst") continue;
                    if (slide.IsElement(child, OfficeXmlNamespaces.PresentationML, "cNvPr")) {
                        uint id = OfficeXmlViewValues.ReadUInt32(slide, child, OfficeXmlNamespaces.None, "id") ?? 0U;
                        if (id > maxId) maxId = id;
                    }
                    pending.Push(child);
                }
            }
            return true;
        }

        // Adds a picture to an editable drawing tree and reuses the part of an identical image.
        private PowerPointImage? TryAddPackageImage(byte[] data, OfficeIMO.OfficeImageFormat imageType, string contentType, string extension,
            long left, long top, long width, long height, string? contentKey = null) {
            if (OwnerDocument is not { } document || !TryGetEditablePackageShapeTree(out OfficeXmlTree slide, out int tree)
                || !TryGetPackageMaxShapeId(out uint maxShapeId) || maxShapeId == uint.MaxValue) return null;
            string? svgRelationshipId = null;
            string relationshipId;
            int pixelWidth, pixelHeight;
            bool added = imageType == OfficeIMO.OfficeImageFormat.Svg
                ? document.TryAddPackageSvgImageParts(PackagePartName!, data, out relationshipId, out svgRelationshipId, out pixelWidth, out pixelHeight)
                : document.TryAddPackageImagePart(PackagePartName!, data, contentType, extension, out relationshipId, out pixelWidth, out pixelHeight, cacheKey: contentKey);
            if (!added) return null;
            uint id = AllocateShapeId();
            string name = GenerateUniqueName("Picture");

            // The picture keeps the image's aspect ratio inside the box, as ContainInFrame fits it.
            if (pixelWidth > 0 && pixelHeight > 0 && width > 0 && height > 0) {
                double imageAspect = pixelWidth / (double)pixelHeight, boxAspect = width / (double)height;
                if (Math.Abs(imageAspect / ((width / 12700D) / (height / 12700D)) - 1D) >= 0.005D) {
                    double newWidth, newHeight;
                    if (imageAspect > boxAspect) {
                        newWidth = width;
                        newHeight = width / imageAspect;
                    } else {
                        newHeight = height;
                        newWidth = height * imageAspect;
                    }
                    left += (long)Math.Round((width - newWidth) / 2);
                    top += (long)Math.Round((height - newHeight) / 2);
                    width = (long)Math.Round(newWidth);
                    height = (long)Math.Round(newHeight);
                }
            }

            int picture = slide.CreateElement(OfficeXmlNamespaces.PresentationML, "pic");
            int nonVisual = PowerPointDocument.Append(slide, picture, OfficeXmlNamespaces.PresentationML, "nvPicPr");
            int drawing = PowerPointDocument.Append(slide, nonVisual, OfficeXmlNamespaces.PresentationML, "cNvPr");
            slide.SetAttribute(drawing, OfficeXmlNamespaces.None, "id", id.ToString(System.Globalization.CultureInfo.InvariantCulture));
            slide.SetAttribute(drawing, OfficeXmlNamespaces.None, "name", name);
            int pictureDrawing = PowerPointDocument.Append(slide, nonVisual, OfficeXmlNamespaces.PresentationML, "cNvPicPr");
            slide.SetAttribute(PowerPointDocument.Append(slide, pictureDrawing, OfficeXmlNamespaces.DrawingML, "picLocks"), OfficeXmlNamespaces.None, "noChangeAspect", "1");
            PowerPointDocument.Append(slide, nonVisual, OfficeXmlNamespaces.PresentationML, "nvPr");
            int fill = PowerPointDocument.Append(slide, picture, OfficeXmlNamespaces.PresentationML, "blipFill");
            int blip = PowerPointDocument.Append(slide, fill, OfficeXmlNamespaces.DrawingML, "blip");
            slide.SetAttribute(blip, OfficeXmlNamespaces.Relationships, "embed", relationshipId);
            if (svgRelationshipId != null) {
                const int drawingNamespace = OfficeXmlNamespaces.DrawingML;
                const string svgNamespace = PowerPointImage.SvgBlipNamespace;
                int extensions = PowerPointDocument.Append(slide, blip, drawingNamespace, "extLst");
                int vectorExtension = PowerPointDocument.Append(slide, extensions, drawingNamespace, "ext");
                slide.SetAttribute(vectorExtension, OfficeXmlNamespaces.None, "uri", OfficeIMO.Core.Internal.OfficeSvgPictureFallback.BlipExtensionUri);
                int vector = slide.CreateElement(slide.Namespaces.GetId(svgNamespace), "svgBlip");
                slide.DeclareNamespace(vector, "asvg", svgNamespace);
                slide.SetAttribute(vector, OfficeXmlNamespaces.Relationships, "embed", svgRelationshipId);
                slide.Append(vectorExtension, vector);
            }
            PowerPointDocument.Append(slide, PowerPointDocument.Append(slide, fill, OfficeXmlNamespaces.DrawingML, "stretch"), OfficeXmlNamespaces.DrawingML, "fillRect");
            AppendRectangle(slide, PowerPointDocument.Append(slide, picture, OfficeXmlNamespaces.PresentationML, "spPr"), left, top, width, height);
            InsertDrawingShape(slide, tree, picture);
            document.MarkPackageEdited();
            return TrackShape(new PowerPointImage(this, slide, picture));
        }

        private static void SetPoint(OfficeXmlTree slide, int element, string first, long firstValue, string second, long secondValue) {
            slide.SetAttribute(element, OfficeXmlNamespaces.None, first, firstValue.ToString(System.Globalization.CultureInfo.InvariantCulture));
            slide.SetAttribute(element, OfficeXmlNamespaces.None, second, secondValue.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        // Adds an auto shape when the drawing tree is editable and has an available ID.
        private PowerPointAutoShape? TryAddPackageShape(OfficePresetShapeType shapeType, string preset, long left, long top, long width, long height, string? name) {
            if (!TryGetEditablePackageShapeTree(out OfficeXmlTree slide, out int tree) || !TryGetPackageMaxShapeId(out _)) return null;
            string shapeName = name ?? GenerateUniqueName(shapeType.ToString());
            uint id = AllocateShapeId();
            int shape = slide.CreateElement(OfficeXmlNamespaces.PresentationML, "sp");
            int nonVisual = PowerPointDocument.Append(slide, shape, OfficeXmlNamespaces.PresentationML, "nvSpPr");
            int drawing = PowerPointDocument.Append(slide, nonVisual, OfficeXmlNamespaces.PresentationML, "cNvPr");
            slide.SetAttribute(drawing, OfficeXmlNamespaces.None, "id", id.ToString(System.Globalization.CultureInfo.InvariantCulture));
            slide.SetAttribute(drawing, OfficeXmlNamespaces.None, "name", shapeName);
            int shapeDrawing = PowerPointDocument.Append(slide, nonVisual, OfficeXmlNamespaces.PresentationML, "cNvSpPr");
            slide.SetAttribute(PowerPointDocument.Append(slide, shapeDrawing, OfficeXmlNamespaces.DrawingML, "spLocks"), OfficeXmlNamespaces.None, "noGrp", "1");
            PowerPointDocument.Append(slide, nonVisual, OfficeXmlNamespaces.PresentationML, "nvPr");
            int properties = PowerPointDocument.Append(slide, shape, OfficeXmlNamespaces.PresentationML, "spPr");
            int transform = PowerPointDocument.Append(slide, properties, OfficeXmlNamespaces.DrawingML, "xfrm");
            SetPoint(slide, PowerPointDocument.Append(slide, transform, OfficeXmlNamespaces.DrawingML, "off"), "x", left, "y", top);
            SetPoint(slide, PowerPointDocument.Append(slide, transform, OfficeXmlNamespaces.DrawingML, "ext"), "cx", width, "cy", height);
            int geometry = PowerPointDocument.Append(slide, properties, OfficeXmlNamespaces.DrawingML, "prstGeom");
            slide.SetAttribute(geometry, OfficeXmlNamespaces.None, "prst", preset);
            PowerPointDocument.Append(slide, geometry, OfficeXmlNamespaces.DrawingML, "avLst");
            if (shapeType == OfficePresetShapeType.Line) PowerPointDocument.Append(slide, properties, OfficeXmlNamespaces.DrawingML, "noFill");
            InsertDrawingShape(slide, tree, shape);
            OwnerDocument!.MarkPackageEdited();
            return TrackShape(new PowerPointAutoShape(this, slide, shape));
        }

        private static void InsertDrawingShape(OfficeXmlTree slide, int tree, int shape) {
            OfficeXmlNode container = new(slide, tree);
            slide.InsertBefore(tree, shape, FindTerminalPresentationExtension(container).Node);
        }

        // A transform and a rectangle preset geometry, as the model writes them into new shapes.
        private static void AppendRectangle(OfficeXmlTree slide, int properties, long left, long top, long width, long height) {
            int transform = PowerPointDocument.Append(slide, properties, OfficeXmlNamespaces.DrawingML, "xfrm");
            int offset = PowerPointDocument.Append(slide, transform, OfficeXmlNamespaces.DrawingML, "off");
            slide.SetAttribute(offset, OfficeXmlNamespaces.None, "x", left.ToString(System.Globalization.CultureInfo.InvariantCulture));
            slide.SetAttribute(offset, OfficeXmlNamespaces.None, "y", top.ToString(System.Globalization.CultureInfo.InvariantCulture));
            int extents = PowerPointDocument.Append(slide, transform, OfficeXmlNamespaces.DrawingML, "ext");
            slide.SetAttribute(extents, OfficeXmlNamespaces.None, "cx", width.ToString(System.Globalization.CultureInfo.InvariantCulture));
            slide.SetAttribute(extents, OfficeXmlNamespaces.None, "cy", height.ToString(System.Globalization.CultureInfo.InvariantCulture));
            int geometry = PowerPointDocument.Append(slide, properties, OfficeXmlNamespaces.DrawingML, "prstGeom");
            slide.SetAttribute(geometry, OfficeXmlNamespaces.None, "prst", "rect");
            PowerPointDocument.Append(slide, geometry, OfficeXmlNamespaces.DrawingML, "avLst");
        }


        // After shapes are added to or removed from the shape tree directly, as header and footer placeholders are, the
        // loaded shape list follows the tree again, keeping the shape objects it already handed out, and new shapes get
        // ids after the ones the tree now uses.
        internal void ShapeTreeEdited() {
            if (!_shapesLoaded) return;
            if (RemovedFromPackage || PackagePartName is not { } part || OwnerDocument?.ReadablePackage is not { } package) return;
            OfficeXmlTree slide = package.GetXml(part);
            int data = slide.FindChild(slide.Root, OfficeXmlNamespaces.PresentationML, "cSld");
            int tree = data == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : slide.FindChild(data, OfficeXmlNamespaces.PresentationML, "spTree");
            var known = new Dictionary<int, PowerPointShape>();
            foreach (PowerPointShape shape in _shapes) {
                if (ReferenceEquals(shape.PackageTree, slide)) known[shape.PackageNode] = shape;
            }
            var shapes = new List<PowerPointShape>(_shapes.Count + 3);
            if (tree != OfficeXmlTree.NoNode) {
                for (int child = slide.FirstChildOf(tree); child != OfficeXmlTree.NoNode; child = slide.NextSiblingOf(child)) {
                    if (slide.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
                    if (known.TryGetValue(child, out PowerPointShape? existing)) shapes.Add(existing);
                    else if (CreatePackageShape(slide, child) is { } shape) shapes.Add(shape);
                }
            }
            _shapes.Clear();
            _shapes.AddRange(shapes);
            if (_shapeIdsResolved) {
                uint maxId = 1;
                foreach (OfficeXmlNode properties in ReadShapeTree().ContentDescendants(OfficeXmlNamespaces.PresentationML, "cNvPr")) {
                    maxId = Math.Max(maxId, properties.UInt32Attribute("id") ?? 0U);
                }
                if (maxId == uint.MaxValue) _shapeIdsExhausted = true;
                else ReserveShapeIdsThrough(maxId + 1U);
            }
        }

        // Materialize only direct drawing children. Extension payloads and unselected compatibility markup
        // stay in the package tree without becoming shapes.
        private void LoadPackageShapes() {
            if (RemovedFromPackage || PackagePartName is not { } part || OwnerDocument?.ReadablePackage is not { } package) {
                throw new InvalidOperationException("The slide is no longer part of the presentation.");
            }
            if (package.TryGetBinaryLength(part, out long length) && length == 0) {
                throw new InvalidDataException("The PowerPoint slide part is empty.");
            }
            OfficeXmlTree slide = package.GetXml(part);
            if (!slide.IsElement(slide.Root, OfficeXmlNamespaces.PresentationML, "sld")) {
                throw new InvalidDataException("The PowerPoint slide part has no slide root.");
            }

            int data = slide.FindChild(slide.Root, OfficeXmlNamespaces.PresentationML, "cSld");
            int tree = data == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : slide.FindChild(data, OfficeXmlNamespaces.PresentationML, "spTree");
            if (tree != OfficeXmlTree.NoNode) {
                for (int child = slide.FirstChildOf(tree); child != OfficeXmlTree.NoNode; child = slide.NextSiblingOf(child)) {
                    if (slide.KindOf(child) != OfficeXmlTreeNodeKind.Element) continue;
                    if (CreatePackageShape(slide, child) is { } shape) _shapes.Add(shape);
                }
            }
            _shapesFromPackage = true;
        }

        // Wraps a drawing child while retaining the part that owns its relationships and the slide that renders it.
        internal PowerPointShape? WrapSlideShape(OfficeXmlNode element, PowerPointPartRef owner) {
            if (element.Tree is not { } tree) return null;
            return owner.Equals(PartRef) ? CreatePackageShape(tree, element.Node) : WrapPartShape(element, owner)?.AttachToPackageSlide(this);
        }

        private PowerPointShape? CreatePackageShape(OfficeXmlTree slide, int element) {
            if (slide.IsElement(element, OfficeXmlNamespaces.PresentationML, "sp")) {
                return slide.FindChild(element, OfficeXmlNamespaces.PresentationML, "txBody") != OfficeXmlTree.NoNode
                    ? new PowerPointTextBox(this, slide, element)
                    : new PowerPointAutoShape(this, slide, element);
            }
            if (slide.IsElement(element, OfficeXmlNamespaces.PresentationML, "pic")) {
                return PowerPointMedia.ReadKind(new OfficeXmlNode(slide, element)) is { } kind
                    ? new PowerPointMedia(this, slide, element, kind)
                    : new PowerPointImage(this, slide, element);
            }
            if (slide.IsElement(element, OfficeXmlNamespaces.PresentationML, "graphicFrame")) {
                int graphic = slide.FindChild(element, OfficeXmlNamespaces.DrawingML, "graphic");
                int data = graphic == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : slide.FindChild(graphic, OfficeXmlNamespaces.DrawingML, "graphicData");
                if (data == OfficeXmlTree.NoNode) return null;
                if (slide.FindChild(data, OfficeXmlNamespaces.DrawingML, "tbl") != OfficeXmlTree.NoNode) return new PowerPointTable(this, slide, element);
                if (slide.FindChild(data, OfficeXmlNamespaces.Chart, "chart") != OfficeXmlTree.NoNode ||
                    new OfficeXmlNode(slide, data).Child(PowerPointChart.Cx, "chart").Exists) return new PowerPointChart(this, slide, element);
                if (slide.FindChild(data, OfficeXmlNamespaces.Diagram, "relIds") != OfficeXmlTree.NoNode) return new PowerPointSmartArt(this, slide, element);
                if (slide.FindChild(data, OfficeXmlNamespaces.PresentationML, "oleObj") != OfficeXmlTree.NoNode) return new PowerPointEmbeddedObject(this, slide, element);
                return null;
            }
            if (slide.IsElement(element, OfficeXmlNamespaces.PresentationML, "grpSp")) return new PowerPointGroupShape(this, slide, element);
            if (slide.IsElement(element, OfficeXmlNamespaces.PresentationML, "cxnSp")) return new PowerPointConnector(this, slide, element);
            return null;
        }
    }
}
