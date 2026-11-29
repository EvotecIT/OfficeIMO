using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        // The layout writer uses package-rooted targets for parts it adds after it starts drawing.
        internal void KeepRootedLayoutTargets() => _rootedAuthoringTargets = true;

        internal bool TryCollectUnusedPackageLayoutContent(PowerPointPartRef owner) {
            if (EditablePackage is not { } package || ReadEditablePackageRelationships(package, owner.Name) is not { } edges) return false;
            foreach (OfficeOpcRelationship edge in edges) {
                if (edge.Type is PowerPointPartRef.HyperlinkRelationshipType or AudioDataRelationshipType or ImageRelationshipType or AuthoredChartRelationship) {
                    owner.RemoveRelationshipIfUnused(edge.Id, owner, deleteDetachedGraph: true);
                }
            }
            return true;
        }

    }
}
