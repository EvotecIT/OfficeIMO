using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private sealed record InboundSlideLinkEdit(OfficeXmlTree Relationships, List<int> RemovedRelationships, List<OfficeXmlNode> Actions,
            PowerPointPartRef Owner, HashSet<string> Sounds);

        private bool TryPlanPackageInboundSlideLinks(OfficeOpcEditablePackage package, PackageSlideList slides,
            string removedPart, string presentationRelationship, HashSet<string> reachable,
            out List<InboundSlideLinkEdit> edits, out Dictionary<string, HashSet<string>> excluded) {
            edits = new List<InboundSlideLinkEdit>();
            excluded = new Dictionary<string, HashSet<string>>(OfficeAsciiIgnoreCaseComparer.Instance);
            string main = PackageGraphPartName(package, slides.Main);
            HashSet<string> surviving = Reachable(package, main, main, presentationRelationship, stopAt: removedPart);
            OfficeOpcPackage? loaded = LoadedPackageForCurrentBytes;
            if (!TryReadSlideRemovalRelationships(package, loaded, null, out _)) return false;
            foreach (string owner in reachable) {
                if (!TryReadSlideRemovalRelationships(package, loaded, owner, out IReadOnlyList<OfficeOpcRelationship> edges)) return false;
                if (!surviving.Contains(owner) || OfficeAsciiIgnoreCaseComparer.Instance.Equals(owner, main) ||
                    OfficeAsciiIgnoreCaseComparer.Instance.Equals(owner, removedPart)) continue;

                HashSet<string>? matchIds = null;
                foreach (OfficeOpcRelationship edge in edges) {
                    if (edge.IsExternal || edge.Type == PowerPointPartRef.HyperlinkRelationshipType ||
                        edge.TargetPartName is not { } target ||
                        !OfficeAsciiIgnoreCaseComparer.Instance.Equals(PackageGraphPartName(package, target), removedPart)) continue;
                    if (edge.Type != PowerPointPartRef.SlideRelationshipType) return false;
                    matchIds ??= new HashSet<string>(StringComparer.Ordinal);
                    if (!matchIds.Add(edge.Id)) return false;
                }
                if (matchIds == null) continue;
                PowerPointPartRef part = PowerPointPartRef.Package(this, owner);
                if (part.Kind is not (PowerPointPartKind.Slide or PowerPointPartKind.SlideLayout or PowerPointPartKind.SlideMaster
                    or PowerPointPartKind.NotesSlide or PowerPointPartKind.NotesMaster) || IsOverPartLimit(package, owner)) return false;

                OfficeXmlTree relationships = package.GetRelationships(owner);
                var removedRelationships = new List<int>(matchIds.Count);
                foreach (string id in matchIds) {
                    int relationship = FindRelationship(relationships, id);
                    if (relationship == OfficeXmlTree.NoNode) return false;
                    removedRelationships.Add(relationship);
                }

                OfficeXmlTree tree = package.GetXml(owner);
                var root = new OfficeXmlNode(tree, tree.Root);
                var actions = new List<OfficeXmlNode>();
                var sounds = new HashSet<string>(StringComparer.Ordinal);
                if (!IsSlideDrawingRoot(root)) return false;
                foreach (OfficeXmlNode action in DrawingContent(root)) {
                    if (action.NamespaceId != LinkDrawingNamespace ||
                        Array.IndexOf(SlideActionMarkup.Names, action.LocalName) < 0 ||
                        action.Attribute(LinkRelationshipNamespace, "id") is not { } id ||
                        !matchIds.Contains(id) ||
                        !IsOwnedSlideLink(action)) continue;
                    foreach (OfficeXmlNode sound in action.Children(LinkDrawingNamespace, "snd")) {
                        if (sound.Attribute(LinkRelationshipNamespace, "embed") is { Length: > 0 } soundId &&
                            edges.Any(edge => edge.Id == soundId && !edge.IsExternal &&
                                edge.Type == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio")) sounds.Add(soundId);
                    }
                    actions.Add(action);
                }
                edits.Add(new InboundSlideLinkEdit(relationships, removedRelationships, actions, part, sounds));
                excluded.Add(owner, matchIds);
            }

            return edits.Count > 0;
        }

        private static bool TryReadSlideRemovalRelationships(OfficeOpcEditablePackage package, OfficeOpcPackage? loaded,
            string? owner, out IReadOnlyList<OfficeOpcRelationship> edges) {
            edges = Array.Empty<OfficeOpcRelationship>();
            IReadOnlyList<OfficeOpcRelationship>? relationships = loaded?.GetRelationships(owner) ?? ReadEditablePackageRelationships(package, owner);
            if (relationships == null) return false;
            foreach (OfficeOpcRelationship relationship in relationships) {
                if (relationship.Id.Length == 0 || relationship.Type.Length == 0) return false;
                XmlConvert.VerifyNCName(relationship.Id);
            }
            edges = relationships;
            return true;
        }

        private void ApplyPackageInboundSlideLinks(List<InboundSlideLinkEdit> edits) {
            foreach (InboundSlideLinkEdit edit in edits) {
                // Custom-show cleanup may already have removed a shared action or relationship.
                foreach (OfficeXmlNode action in edit.Actions) {
                    if (action.Parent.Exists) action.Tree!.RemoveKeepingAdjacentMarkup(action.Node);
                }
                foreach (int relationship in edit.RemovedRelationships) {
                    if (edit.Relationships.ParentOf(relationship) != OfficeXmlTree.NoNode)
                        edit.Relationships.RemoveKeepingAdjacentMarkup(relationship);
                }
                edit.Owner.MarkEdited();
            }
            InvalidatePackageRelationships();
        }

        private static void PruneUnusedInboundSlideSounds(List<InboundSlideLinkEdit> edits) {
            foreach (InboundSlideLinkEdit edit in edits) {
                foreach (string sound in edit.Sounds) edit.Owner.RemoveRelationshipIfUnused(sound, edit.Owner);
            }
        }
    }
}
