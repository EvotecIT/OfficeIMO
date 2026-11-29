using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// The SDK side of a shape: its constructor over an SDK element, binding to the SDK element, and the SDK element
    /// helpers that shape members not yet on the element handle use.
    /// </summary>
    public abstract partial class PowerPointShape {
        internal PowerPointShape(OpenXmlElement element, OpenXmlPartContainer? ownerPart = null)
            : this(PowerPointPartRef.FromSdk(ownerPart as OpenXmlPart), OfficeXmlNode.FromSdk(element)) {
        }

        internal OpenXmlElement Element => _boundElement.SdkElement as OpenXmlElement ?? BindSdkElement();

        /// <summary>Binds a package-backed shape to its SDK element now, while the slide the SDK opened is unchanged.</summary>
        internal void BindSdk() {
            if (_boundElement.Exists || PackageTree == null) return;
            try {
                BindSdkElement();
            } catch (InvalidOperationException) {
                // A shape the opened slide doesn't have where expected reports it when it is used, not while the SDK opens.
            }
        }
        internal OpenXmlPart? RelationshipOwnerPart {
            get => _boundRelationshipOwner.SdkPart as OpenXmlPart ?? (PackageTree == null ? null : !PackagePart.IsNone ? PackagePartForSdk() : OwnerSlide?.SlidePart);
            private set => _boundRelationshipOwner = PowerPointPartRef.FromSdk(value);
        }

        /// <summary>Whether the shape works on its slide's package tree rather than an SDK element.</summary>
        internal bool IsPackageBacked => _boundElement.IsNone;

        private OpenXmlElement BindSdkElement() {
            OpenXmlElement element = !PackagePart.IsNone
                ? (OpenXmlElement)PowerPointSlide.BindPackageNode(PackagePart, PackageTree!, PackageNode)
                : PowerPointSlide.BindPackageElement(OwnerSlide!, PackageTree!, PackageNode);
            _boundElement = OfficeXmlNode.FromSdk(element);
            return element;
        }

        // The SDK part of a layout or master shape held in the package, opening the SDK when it is not open.
        private OpenXmlPart? PackagePartForSdk() {
            if (PackagePart.Current.SdkPart == null && PackagePart.Document is { } document) _ = document.OpenXmlDocument;
            return PackagePart.Current.SdkPart as OpenXmlPart;
        }

        internal PowerPointShape AttachTo(PowerPointSlide slide, OpenXmlPartContainer? ownerPart = null) {
            OwnerSlide = slide;
            RelationshipOwnerPart = ownerPart as OpenXmlPart ?? RelationshipOwnerPart ?? slide.SlidePart;
            return this;
        }

        private static bool IsDrawingElement(OpenXmlElement element) =>
            element is Shape or ConnectionShape or Picture or GraphicFrame or GroupShape;
    }
}
