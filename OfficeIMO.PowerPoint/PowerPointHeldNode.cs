using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// An element held by a wrapper, such as a table cell or custom show. An owned package node binds to the same
    /// element when the SDK opens.
    /// </summary>
    internal sealed class PowerPointHeldNode : IPackageSdkBinding {
        private OfficeXmlNode _element;
        private PowerPointPartRef _packagePart;
        private PowerPointSlide? _packageSlide;
        private readonly bool _preserveDetached;
        // Whether the element was removed before the package that held it went.
        private bool _removed;

        internal PowerPointHeldNode(OfficeXmlNode element, PowerPointShape owner)
            : this(element, element.Tree == null ? default : owner.OwnerPartRef, owner.OwnerSlide) { }

        internal PowerPointHeldNode(OfficeXmlNode element, PowerPointPartRef part, PowerPointSlide? slide = null,
            bool preserveDetached = false) {
            _element = element;
            if (element.Tree == null) return;
            _packagePart = part;
            _packageSlide = slide;
            _preserveDetached = preserveDetached;
            _packagePart.Document?.RegisterPackageBinding(this);
        }

        /// <summary>The element as it is held now: once the SDK opened, a package node is its SDK element.</summary>
        internal OfficeXmlNode Element {
            get {
                ResolveLayoutMove();
                ThrowIfRemoved();
                // A removed slide's part name can be reused by a new slide, so its content never binds; an element removed
                // from its table has no place in the SDK and stays as it is.
                if (_element.Tree != null && _element.IsAttached && !_packagePart.IsNone && _packagePart.Document is { IsSdkLoaded: true } && _packageSlide is not { RemovedFromPackage: true }) {
                    _element = OfficeXmlNode.FromSdk(PowerPointSlide.BindPackageNode(_packagePart, _element.Tree, _element.Node));
                }
                return _element;
            }
        }

        internal PowerPointPartRef OwnerPart {
            get {
                ResolveLayoutMove();
                return OwnerSlideRemoved ? default : _packagePart.Current;
            }
        }

        /// <summary>
        /// The SDK element, for code that still works on SDK elements; a package node opens the SDK and binds to the same
        /// element there.
        /// </summary>
        internal object RequireSdkElement() {
            OfficeXmlNode element = Element;
            if (element.SdkElement is { } sdk) return sdk;
            if (_packageSlide is { RemovedFromPackage: true }) throw new InvalidOperationException("The slide is no longer part of the presentation.");
            if (element.Tree != null && !_packagePart.IsNone) return PowerPointSlide.BindPackageNode(_packagePart, element.Tree, element.Node);
            throw new InvalidOperationException("The element is not held in an SDK part.");
        }

        private void ResolveLayoutMove() {
            if (_element.Tree == null || _packagePart.Document is not { } document ||
                !document.TryResolveLayoutNodeMove(_element, out OfficeXmlNode element, out PowerPointSlide? slide) || slide == null) return;
            _element = element;
            _packageSlide = slide;
            _packagePart = slide.PartRef;
        }

        void IPackageSdkBinding.InvalidateRemoved(bool sdkOpening) {
            ResolveLayoutMove();
            bool retained = _packageSlide?.IsInDetachedPackageShape(_element) == true;
            if (!_removed && _element.Tree != null && (OwnerSlideRemoved
                ? _packageSlide?.RetainsClearedPackageContent != true || !retained
                : sdkOpening && !_preserveDetached && !_element.IsAttached && !retained)) _removed = true;
        }

        private void ThrowIfRemoved() {
            if (_removed) throw new InvalidOperationException("The content was removed from the presentation.");
        }

        private bool OwnerSlideRemoved => _packageSlide is { RemovedFromPackage: true };

        void IPackageSdkBinding.BindSdk() {
            try {
                _ = Element;
            } catch (InvalidOperationException) {
                // An element the opened slide doesn't have where expected reports it when it is used.
            }
        }
    }
}
