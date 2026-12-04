using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Adds, copies and removes slide masters and layouts and keeps their presentation identifiers in sync.
    /// </summary>
    public sealed partial class PowerPointDocument {
        // Slide master ids and slide layout ids share one identifier space that starts at 2^31.
        private const uint FirstMasterOrLayoutId = 2147483648U;

        /// <summary>
        ///     Adds a new slide master with the default Office theme and the standard set of layouts, at the end of
        ///     the master list.
        /// </summary>
        public PowerPointSlideMaster AddSlideMaster(string? name = null) {
            ThrowIfDisposed();
            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The presentation cannot be edited.");
            using var source = new MemoryStream(DefaultPackage.Value, writable: false);
            using var scaffold = OfficeOpcEditablePackage.Open(source);
            string masterName = RelatedParts(scaffold, PowerPointPackageModel.PresentationPartName, SlideMasterRelationshipType).First();
            PowerPointSlideMaster master = TryCopyPackageMaster(package, scaffold, masterName)
                ?? throw new InvalidDataException("The default PowerPoint slide master could not be copied.");
            master.Name = name ?? "Slide Master " + MasterPartRefs().Count.ToString(System.Globalization.CultureInfo.InvariantCulture);
            return master;
        }

        internal PowerPointSlideMaster CloneMaster(PowerPointSlideMaster source) {
            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The presentation cannot be edited.");
            return TryCopyPackageMaster(package, package, source.PartName)
                ?? throw new InvalidDataException("The slide master or its related parts could not be copied.");
        }

        internal void RemoveMaster(PowerPointSlideMaster master) {
            if (MasterPartRefs().Count <= 1) {
                throw new InvalidOperationException("A presentation must keep at least one slide master.");
            }

            int used = master.Layouts.Sum(layout => layout.Slides.Count);
            if (used > 0) {
                throw new InvalidOperationException("Slide master '" + master.Name + "' has layouts used by " + used
                    + " slide(s). Move those slides to another master's layout first.");
            }

            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The presentation cannot be edited.");
            IReadOnlyList<PowerPointSlideLayout> layouts = master.Layouts;
            RemovePackageSurface(package, PresentationPartRef, master.PartRef, SlideMasterRelationshipType, "sldMasterId");
            foreach (PowerPointSlideLayout layout in layouts) ForgetSurface(layout);
            ForgetSurface(master);
        }

        internal void EnsureLayoutCanBeRemoved(PowerPointSlideLayout layout) {
            if (EditablePackage == null) {
                throw new InvalidOperationException("The presentation cannot be edited.");
            }
            PowerPointSlideMaster master = layout.Master;
            if (master.PartRef.RelationshipIdOf(layout.PartRef, SlideLayoutRelationshipType) == null) {
                throw new InvalidOperationException("The slide layout is no longer part of the presentation.");
            }
            if (master.OrderedLayoutParts().Count() <= 1) {
                throw new InvalidOperationException("Slide master '" + master.Name + "' must keep at least one layout.");
            }
        }

        internal void RemoveLayout(PowerPointSlideLayout layout) {
            EnsureLayoutCanBeRemoved(layout);
            PowerPointSlideMaster master = layout.Master;
            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The presentation cannot be edited.");
            RemovePackageSurface(package, master.PartRef, layout.PartRef, SlideLayoutRelationshipType, "sldLayoutId");
            ForgetSurface(layout);
        }

        internal PowerPointSlideLayout AddLayout(PowerPointSlideMaster master, string name, PowerPointSlideLayoutType layoutType) {
            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The presentation cannot be edited.");
            return AddPackageLayout(package, master, name, layoutType.ToOpenXmlToken());
        }

        internal PowerPointSlideLayout DuplicateLayout(PowerPointSlideLayout source) {
            OfficeOpcEditablePackage package = EditablePackage
                ?? throw new InvalidOperationException("The presentation cannot be edited.");
            return TryCopyPackageLayout(package, source)
                ?? throw new InvalidDataException("The slide layout or its related parts could not be copied.");
        }

        internal uint NextMasterOrLayoutId() {
            uint max = FirstMasterOrLayoutId - 1U;
            const int p = OfficeXmlNamespaces.PresentationML;
            foreach (OfficeXmlNode entry in PresentationPartRef.Root.Child(p, "sldMasterIdLst").Children(p, "sldMasterId")) {
                max = Math.Max(max, entry.UInt32Attribute("id") ?? 0U);
            }

            foreach (PowerPointPartRef master in MasterPartRefs()) {
                foreach (OfficeXmlNode entry in master.Root.Child(p, "sldLayoutIdLst").Children(p, "sldLayoutId")) {
                    max = Math.Max(max, entry.UInt32Attribute("id") ?? 0U);
                }
            }

            if (max == uint.MaxValue) {
                throw new InvalidOperationException("The presentation has exhausted the slide master and layout identifier range.");
            }

            return max + 1U;
        }
    }
}
