using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Shape members read and edited on the slide's package tree while the SDK is not open. Each returns false when it
    /// can't answer exactly as the SDK element would, and the member then binds the shape and reads it through the SDK.
    /// </summary>
    public abstract partial class PowerPointShape : IPackageSdkBinding {
        internal PowerPointSlide? OwnerSlide { get; private set; }

        /// <summary>The slide tree that holds the shape and its address in that tree.</summary>
        internal OfficeXmlTree? PackageTree { get; private set; }
        internal int PackageNode { get; private set; }

        private OfficeXmlNode _boundElement;
        private PowerPointPartRef _boundRelationshipOwner;

        internal PowerPointShape(PowerPointPartRef part, OfficeXmlNode element) {
            if (element.Tree is { } tree) {
                SetPackageElement(part, tree, element.Node);
            } else {
                _boundElement = element;
                _boundRelationshipOwner = part;
            }
        }

        // A shape of a slide whose SDK part is not open: it reads and edits its element in the slide's package tree, and
        // anything it does not do there opens the SDK and binds the shape to the same element there.
        internal PowerPointShape(PowerPointSlide slide, OfficeXmlTree tree, int node) {
            OwnerSlide = slide;
            PackageTree = tree;
            PackageNode = node;
        }

        // A shape of a layout's or master's package tree; it binds to the same element when the SDK opens.
        internal PowerPointShape(OpenXml.PowerPointPartRef part, OfficeXmlTree tree, int node) {
            SetPackageElement(part, tree, node);
        }

        private void SetPackageElement(PowerPointPartRef part, OfficeXmlTree tree, int node) {
            PackagePart = part;
            PackageTree = tree;
            PackageNode = node;
            part.Document?.RegisterPackageBinding(this);
        }

        internal void MovePackageShape(PowerPointSlide slide, OfficeXmlNode element) {
            OwnerSlide = slide;
            PackageTree = element.Tree;
            PackageNode = element.Node;
            PackagePart = default;
        }

        /// <summary>The layout or master part whose package tree holds the shape, or none for a slide's shape.</summary>
        internal PowerPointPartRef PackagePart { get; private set; }

        void IPackageSdkBinding.BindSdk() => BindSdk();

        // A layout or master shape is removed only with its part, which nothing reads afterwards.
        void IPackageSdkBinding.InvalidateRemoved(bool sdkOpening) {
        }

        /// <summary>The element represented by this shape.</summary>
        internal OfficeXmlNode XmlElement {
            get {
                if (TryGetPackageElement(out OfficeXmlTree tree, out int node)) return new OfficeXmlNode(tree, node);
                if (_boundElement.Exists) return _boundElement;
                throw new InvalidOperationException("The shape is no longer attached to the presentation.");
            }
        }

        /// <summary>The part that holds the shape: its slide's part, or the layout, master or notes part it was read from.</summary>
        internal PowerPointPartRef OwnerPartRef {
            get {
                if (TryGetPackageElement(out _, out _)) return !PackagePart.IsNone ? PackagePart : OwnerSlide?.PartRef ?? default;
                PowerPointPartRef current = _boundElement.SdkElement is { } element
                    ? PowerPointPartRef.FromSdk(OfficeSdkXml.PartOf(element)) : default;
                if (!current.IsNone) return current;
                PowerPointPartRef owner = _boundRelationshipOwner.Current;
                return owner.IsNone ? OwnerSlide?.PartRef ?? default : owner;
            }
        }

        internal PowerPointShape AttachTo(PowerPointSlide slide, PowerPointPartRef owner = default) {
            OwnerSlide = slide;
            if (!owner.IsNone) _boundRelationshipOwner = owner;
            else if (_boundRelationshipOwner.IsNone) _boundRelationshipOwner = slide.PartRef;
            return this;
        }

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

        /// <summary>The shape's package tree and element while it works without the SDK, or false once it is bound.</summary>
        internal bool TryGetPackageElement(out OfficeXmlTree tree, out int node) {
            tree = PackageTree!;
            node = PackageNode;
            // Once the SDK opened the package, the tree is gone and the shape binds to the SDK element instead.
            if (!IsPackageBacked || tree == null) return false;
            return OwnerSlide != null
                ? (!OwnerSlide.RemovedFromPackage && OwnerSlide.OwnerDocument?.IsSdkLoaded == false)
                  || ((!OwnerSlide.RemovedFromPackage || OwnerSlide.RetainsClearedPackageContent)
                      && OwnerSlide.IsInDetachedPackageShape(new OfficeXmlNode(tree, node)))
                : !PackagePart.IsNone && !PackagePart.IsSdk && PackagePart.Document?.IsSdkLoaded == false;
        }

        /// <summary>
        /// The package to edit the shape in: false when the document can't be edited without the SDK, and the member then
        /// edits the shape through it.
        /// </summary>
        internal bool TryEditPackage(out OfficeXmlTree tree, out int node) {
            node = PackageNode;
            tree = PackageTree!;
            return TryGetPackageElement(out tree, out node) && (OwnerSlide?.OwnerDocument ?? PackagePart.Document)!.CanEditPackage;
        }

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
                PowerPointLayoutBox? bounds = PowerPointSlide.GetExportPlaceholderBounds(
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

        internal bool HasPlaceholderShape => !ShapePlaceholderElement.IsNone;

        /// <summary>Records that the shape's package tree changed, so the next save or SDK open writes it.</summary>
        internal void MarkPackageEdited() => (OwnerSlide?.OwnerDocument ?? PackagePart.Document)?.MarkPackageEdited();
    }
}
