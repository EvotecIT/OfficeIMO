using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        // The layout writer uses package-rooted targets for parts it adds after it starts drawing.
        internal void KeepRootedLayoutTargets() => _rootedAuthoringTargets = true;

        internal string? LinkPackageLayoutContent(PowerPointPartRef owner, PowerPointRelationship relationship) {
            OfficeOpcEditablePackage package = EditablePackage ?? throw new InvalidOperationException("The presentation can't be edited.");
            string normalized = OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type);
            string target;
            if (normalized == PowerPointPartRef.HyperlinkRelationshipType) {
                target = relationship.Target;
                IReadOnlyList<OfficeOpcRelationship> links = ReadEditablePackageRelationships(package, owner.Name) ?? Array.Empty<OfficeOpcRelationship>();
                foreach (OfficeOpcRelationship known in links) {
                    if (known.Type == normalized && known.IsExternal == relationship.IsExternal &&
                        string.Equals(known.Target, target, StringComparison.Ordinal)) return known.Id;
                }
            } else if (relationship.IsExternal) {
                target = relationship.Target;
            } else {
                if (relationship.TargetPart.IsNone) return null;
                target = relationship.TargetPart.Name;
                if (!IsReferenceRelationship(normalized) &&
                    owner.RelationshipIdOf(relationship.TargetPart, normalized) is { } existing) return existing;
            }
            string id = package.AddRelationship(owner.Name, relationship.Type, target, relationship.IsExternal, OfficeOpcEditablePackage.RandomRelationshipId());
            PackageStructureChanged();
            return id;
        }

        // Removing the new staging slide removes its notes. With an existing notes master there is no separate part
        // to restore just because a callback added notes to that slide.
        internal bool NewLayoutSlideCanDiscardNotes(PowerPointSlide slide) {
            if (EditablePackage == null) return false;
            const int p = OfficeXmlNamespaces.PresentationML;
            const string notesMaster = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesMaster";
            PowerPointPartRef presentation = PresentationPartRef;
            PowerPointPartRef master = presentation.RelatedPart(notesMaster);
            if (!master.Root.Is(p, "notesMaster") || master.RelatedPart(PowerPointPartRef.ThemeRelationshipType).IsNone ||
                presentation.RelationshipIdOf(master, notesMaster) is not { } id) return false;
            foreach (OfficeXmlNode item in presentation.Root.Child(p, "notesMasterIdLst").Children(p, "notesMasterId")) {
                if (item.Attribute(OfficeXmlNamespaces.Relationships, "id") == id) return true;
            }
            return false;
        }

        internal void CollectUnusedPackageLayoutContent(PowerPointPartRef owner) {
            if (EditablePackage is not { } package || ReadEditablePackageRelationships(package, owner.Name) is not { } edges) {
                throw new InvalidDataException("The slide relationships could not be read during layout.");
            }
            foreach (OfficeOpcRelationship edge in edges) {
                if (edge.Type is PowerPointPartRef.HyperlinkRelationshipType or AudioDataRelationshipType or ImageRelationshipType or AuthoredChartRelationship) {
                    owner.RemoveRelationshipIfUnused(edge.Id, owner, deleteDetachedGraph: true);
                }
            }
        }
    }
}
