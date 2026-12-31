using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        private static PowerPointShape? WrapShapeForWrite(PowerPointPartRef owner, OfficeXmlNode element) {
            if (owner.Kind != PowerPointPartKind.Slide && element.Is(Pml, "pic") && PowerPointMedia.ReadKind(element).HasValue) {
                return null;
            }
            return PowerPointSlide.WrapPartShape(element, owner);
        }

        internal static IReadOnlyList<PowerPointShape> ReadGroupChildrenForWrite(PowerPointGroupShape group,
            out string? unsupportedReason) {
            IReadOnlyList<PowerPointShape> children = ReadGroupChildren(group, out unsupportedReason);
            if (unsupportedReason == null && children.Count == 0) unsupportedReason = "Binary PowerPoint groups must contain at least one drawable child.";
            return children;
        }

        /// <summary>The shapes of a group that binary PowerPoint can hold. Files with groups of only unknown shapes exist, so none is not an error here.</summary>
        internal static IReadOnlyList<PowerPointShape> ReadGroupChildren(PowerPointGroupShape group, out string? unsupportedReason) {
            ArgumentNullException.ThrowIfNull(group);
            unsupportedReason = null;
            PowerPointPartRef owner = group.OwnerPartRef;
            if (owner.IsNone) {
                unsupportedReason = "The group shape has no owning package part for its nested content.";
                return Array.Empty<PowerPointShape>();
            }
            var result = new List<PowerPointShape>();
            foreach (OfficeXmlNode element in group.XmlElement.Children()) {
                if (IsGroupProperties(element)) continue;
                PowerPointShape? child = group.OwnerSlide is { } slide
                    ? slide.WrapSlideShape(element, owner)
                    : WrapShapeForWrite(owner, element);
                if (child == null) {
                    unsupportedReason = $"The group contains '{element.LocalName}' content that is not yet encoded by the native binary writer.";
                    return result;
                }
                result.Add(child);
            }
            return result;
        }
    }
}
