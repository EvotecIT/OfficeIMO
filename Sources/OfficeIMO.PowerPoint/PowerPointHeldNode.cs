using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>Tracks the element and owner for a table cell, custom show or other content wrapper.</summary>
    internal sealed class PowerPointHeldNode : IPackageElementLifetime {
        private OfficeXmlNode _element;
        private PowerPointPartRef _packagePart;
        private PowerPointSlide? _packageSlide;
        // Whether the element was removed before the package that held it went.
        private bool _removed;

        internal PowerPointHeldNode(OfficeXmlNode element, PowerPointShape owner)
            : this(element, element.Tree == null ? default : owner.OwnerPartRef, owner.OwnerSlide) { }

        internal PowerPointHeldNode(OfficeXmlNode element, PowerPointPartRef part, PowerPointSlide? slide = null) {
            _element = element;
            if (element.Tree == null) return;
            _packagePart = part;
            _packageSlide = slide;
            _packagePart.Document?.RegisterPackageElement(this);
        }

        internal OfficeXmlNode Element {
            get {
                ResolveLayoutMove();
                ThrowIfRemoved();
                return _element;
            }
        }

        internal PowerPointPartRef OwnerPart {
            get {
                ResolveLayoutMove();
                return OwnerSlideRemoved ? default : _packagePart;
            }
        }

        internal PowerPointSlide? OwnerSlide {
            get {
                ResolveLayoutMove();
                return _packageSlide;
            }
        }

        private void ResolveLayoutMove() {
            if (_element.Tree == null || _packagePart.Document is not { } document ||
                !document.TryResolveLayoutNodeMove(_element, out OfficeXmlNode element, out PowerPointSlide? slide) || slide == null) return;
            _element = element;
            _packageSlide = slide;
            _packagePart = slide.PartRef;
        }

        void IPackageElementLifetime.InvalidateRemoved() {
            ResolveLayoutMove();
            if (!_removed && OwnerSlideRemoved &&
                (_packageSlide!.RetainsClearedPackageContent != true || !_packageSlide.IsInDetachedPackageShape(_element))) _removed = true;
        }

        private void ThrowIfRemoved() {
            if (_removed) throw new InvalidOperationException("The content was removed from the presentation.");
        }

        private bool OwnerSlideRemoved => _packageSlide is { RemovedFromPackage: true };
    }
}
