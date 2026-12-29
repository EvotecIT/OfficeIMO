using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public abstract partial class PowerPointShape {
        internal PowerPointSlide? OwnerSlide { get; private set; }

        /// <summary>The slide tree that holds the shape and its address in that tree.</summary>
        internal OfficeXmlTree? PackageTree { get; private set; }
        internal int PackageNode { get; private set; }

        internal PowerPointShape(PowerPointPartRef part, OfficeXmlNode element) {
            SetPackageElement(part, element.Tree ?? throw new ArgumentException("The shape must have a tree.", nameof(element)), element.Node);
        }

        internal PowerPointShape(PowerPointSlide slide, OfficeXmlTree tree, int node) {
            OwnerSlide = slide;
            PackageTree = tree;
            PackageNode = node;
        }

        internal PowerPointShape(PowerPointPartRef part, OfficeXmlTree tree, int node) {
            SetPackageElement(part, tree, node);
        }

        private void SetPackageElement(PowerPointPartRef part, OfficeXmlTree tree, int node) {
            PackagePart = part;
            PackageTree = tree;
            PackageNode = node;
        }

        internal void MovePackageShape(PowerPointSlide slide, OfficeXmlNode element) {
            OwnerSlide = slide;
            PackageTree = element.Tree;
            PackageNode = element.Node;
            PackagePart = default;
        }

        /// <summary>The layout or master part whose package tree holds the shape, or none for a slide's shape.</summary>
        internal PowerPointPartRef PackagePart { get; private set; }

        /// <summary>The element represented by this shape.</summary>
        internal OfficeXmlNode XmlElement {
            get {
                if (TryGetPackageElement(out OfficeXmlTree tree, out int node)) return new OfficeXmlNode(tree, node);
                throw new InvalidOperationException("The shape is no longer attached to the presentation.");
            }
        }

        /// <summary>The part that holds the shape: its slide's part, or the layout, master or notes part it was read from.</summary>
        internal PowerPointPartRef OwnerPartRef => !PackagePart.IsNone ? PackagePart : OwnerSlide?.PartRef ?? default;

        internal PowerPointShape AttachToPackageSlide(PowerPointSlide slide) {
            OwnerSlide = slide;
            return this;
        }

        /// <summary>The slide the shape is on, or none for a shape of a layout or master.</summary>
        internal PowerPointPartRef SlidePartRef {
            get {
                PowerPointPartRef owner = OwnerPartRef;
                return owner.Kind == PowerPointPartKind.Slide ? owner : OwnerSlide?.PartRef ?? default;
            }
        }

        /// <summary>The shape's tree and element if the shape still belongs to its original or retained content.</summary>
        internal bool TryGetPackageElement(out OfficeXmlTree tree, out int node) {
            tree = PackageTree!;
            node = PackageNode;
            return tree != null && (OwnerSlide == null
                ? !PackagePart.IsNone
                : !OwnerSlide.RemovedFromPackage || (OwnerSlide.RetainsClearedPackageContent &&
                    OwnerSlide.IsInDetachedPackageShape(new OfficeXmlNode(tree, node))));
        }

        internal bool TryEditPackage(out OfficeXmlTree tree, out int node) =>
            TryGetPackageElement(out tree, out node) && (OwnerSlide?.OwnerDocument ?? PackagePart.Document)!.CanEditPackage;

        // The non-visual properties container of each drawing element, and the drawing-properties child the model adds
        // with it.
        private static string? NonVisualContainer(string localName) => localName switch {
            "sp" => "nvSpPr",
            "cxnSp" => "nvCxnSpPr",
            "pic" => "nvPicPr",
            "graphicFrame" => "nvGraphicFramePr",
            "grpSp" => "nvGrpSpPr",
            _ => null
        };

        private static string NonVisualDrawingChild(string localName) => localName switch {
            "sp" => "cNvSpPr",
            "cxnSp" => "cNvCxnSpPr",
            "pic" => "cNvPicPr",
            "graphicFrame" => "cNvGraphicFramePr",
            _ => "cNvGrpSpPr"
        };

        /// <summary>
        /// The shape's <c>p:cNvPr</c>; with <paramref name="create"/> the non-visual properties are added as the model adds
        /// them when they are missing. None for an element that has no non-visual properties.
        /// </summary>
        internal OfficeXmlNode NonVisualDrawingElement(bool create) => NonVisualDrawingElement(XmlElement, create);

        internal static OfficeXmlNode NonVisualDrawingElement(OfficeXmlNode element, bool create) {
            if (element.NamespaceId != OfficeXmlNamespaces.PresentationML || NonVisualContainer(element.LocalName) is not { } containerName) return default;
            OfficeXmlNode container = element.Child(OfficeXmlNamespaces.PresentationML, containerName);
            if (container.IsNone) {
                if (!create) return default;
                OfficeXmlNode created = element.CreateElement(OfficeXmlNamespaces.PresentationML, containerName);
                created.Append(created.CreateElement(OfficeXmlNamespaces.PresentationML, "cNvPr"));
                OfficeXmlNode drawing = created.Append(created.CreateElement(OfficeXmlNamespaces.PresentationML, NonVisualDrawingChild(element.LocalName)));
                if (element.LocalName == "sp") drawing.Append(drawing.CreateElement(OfficeXmlNamespaces.DrawingML, "spLocks")).SetAttribute("noGrp", "1");
                created.Append(created.CreateElement(OfficeXmlNamespaces.PresentationML, "nvPr"));
                container = element.InsertBefore(created, element.FirstChild);
            }
            OfficeXmlNode properties = container.Child(OfficeXmlNamespaces.PresentationML, "cNvPr");
            if (properties.IsNone && create) properties = container.InsertBefore(container.CreateElement(OfficeXmlNamespaces.PresentationML, "cNvPr"), container.FirstChild);
            return properties;
        }

        /// <summary>The shape's <c>p:ph</c>, or none.</summary>
        internal OfficeXmlNode ShapePlaceholderElement {
            get {
                OfficeXmlNode element = XmlElement;
                if (element.NamespaceId != OfficeXmlNamespaces.PresentationML || element.LocalName == "grpSp" || NonVisualContainer(element.LocalName) is not { } containerName) return default;
                return element.Child(OfficeXmlNamespaces.PresentationML, containerName).Child(OfficeXmlNamespaces.PresentationML, "nvPr").Child(OfficeXmlNamespaces.PresentationML, "ph");
            }
        }

        /// <summary>
        /// The shape's bounds in points for export: its own transform, or else its placeholder's on the layout or master.
        /// </summary>
        internal bool TryGetExportBoundsPoints(out double left, out double top, out double width, out double height) {
            bool found = TryGetBoundsPoints(out left, out top, out width, out height);
            if (found && width > 0D && height > 0D) return true;
            OfficeXmlNode placeholder = ShapePlaceholderElement;
            if (OwnerSlide != null && !placeholder.IsNone) {
                OfficeRect? bounds = PowerPointSlide.GetExportPlaceholderBounds(
                    OwnerSlide.PartRef.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType), placeholder);
                if (bounds.HasValue) {
                    left = bounds.Value.Left.ToPoints();
                    top = bounds.Value.Top.ToPoints();
                    width = bounds.Value.Width.ToPoints();
                    height = bounds.Value.Height.ToPoints();
                    return width > 0D && height > 0D;
                }
            }
            return found;
        }

        /// <summary>The bounds of the shape. A placeholder that states none takes them from its layout or master.</summary>
        internal OfficeRect GetInheritedBounds() {
            var own = new OfficeRect(Left, Top, Width, Height);
            OfficeXmlNode placeholder = ShapePlaceholderElement;
            if (placeholder.IsNone || TransformPoint("ext", create: false).Exists) return own;
            PowerPointPartRef layout = OwnerPartRef.Kind == PowerPointPartKind.SlideLayout ? OwnerPartRef
                : OwnerPartRef.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
            OfficeRect? inherited = layout.IsNone ? null : PowerPointSlide.GetExportPlaceholderBounds(layout, placeholder);
            if (inherited is not OfficeRect bounds) return own;
            return TransformPoint("off", create: false).Exists ? new OfficeRect(Left, Top, bounds.Width, bounds.Height) : bounds;
        }

        internal bool HasPlaceholderShape => !ShapePlaceholderElement.IsNone;

        /// <summary>Records that the shape's package tree changed, so the next save writes it.</summary>
        internal void MarkPackageEdited() => (OwnerSlide?.OwnerDocument ?? PackagePart.Document)?.MarkPackageEdited();
    }
}
