using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const int LinkDrawingNamespace = OfficeXmlNamespaces.DrawingML;
        private const int LinkPresentationNamespace = OfficeXmlNamespaces.PresentationML;
        private const int LinkRelationshipNamespace = OfficeXmlNamespaces.Relationships;
        private static class SlideActionMarkup {
            internal static readonly string[] Names = { "hlinkClick", "hlinkMouseOver", "hlinkHover" };
        }

        private void RemoveOwnedCustomShow(OfficeOpcEditablePackage package, PowerPointCustomShow show) {
            PowerPointPartRef presentation = CustomShowPartForEdit();

            OfficeXmlNode node = RequireOwnedCustomShow(presentation, show);
            uint? id = PowerPointCustomShow.ReadId(node);
            List<CustomShowLinkEdit>? edits = null;
            if (id is uint showId && !TryPlanOwnedCustomShowLinks(package, presentation, new[] { showId }, out edits))
                throw new InvalidDataException("The custom show's slide links could not be read.");

            OfficeXmlNode list = node.Parent;
            // Keep the detached show readable after the package that held it has been released.
            OfficeXmlTree tree = node.Tree!;
            tree.RetainSourceBytes();
            tree.RemoveKeepingAdjacentMarkup(node.Node);
            if (KnownCustomShowChild(list, "custShow").IsNone) tree.RemoveKeepingAdjacentMarkup(list.Node);
            ApplyOwnedCustomShowLinkEdits(edits);
            PruneUnusedCustomShowSounds(package, edits);
            presentation.MarkEdited();
        }

        private static void ApplyOwnedCustomShowLinkEdits(List<CustomShowLinkEdit>? edits) {
            if (edits == null) return;
            foreach (CustomShowLinkEdit edit in edits) {
                foreach (OfficeXmlNode action in edit.Actions) action.Tree!.RemoveKeepingAdjacentMarkup(action.Node);
                if (edit.Relationships is { } relationships) {
                    foreach (int relationship in edit.RemovedRelationships!) relationships.RemoveKeepingAdjacentMarkup(relationship);
                    edit.Owner.Document!.InvalidatePackageRelationships();
                }
                edit.Owner.MarkEdited();
            }
        }

        private void PruneUnusedCustomShowSounds(OfficeOpcEditablePackage package, List<CustomShowLinkEdit>? edits) {
            if (edits == null) return;
            HashSet<string>? pruned = null;
            foreach (CustomShowLinkEdit edit in edits) {
                if (edit.DetachedSounds == null) continue;
                pruned ??= new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
                foreach (string target in edit.DetachedSounds) {
                    if (pruned.Add(target) && package.PartExists(target)) PruneDetachedPartGraph(package, target);
                }
            }
        }

        private sealed record CustomShowLinkEdit(PowerPointPartRef Owner, List<OfficeXmlNode> Actions,
            OfficeXmlTree? Relationships, List<int>? RemovedRelationships, List<string>? DetachedSounds);

        private bool TryPlanOwnedCustomShowLinks(OfficeOpcEditablePackage package, PowerPointPartRef presentation,
            ICollection<uint> showIds, out List<CustomShowLinkEdit>? edits) {
            edits = null;
            try {
                using var parts = LegacyPptPackageView.Inspect(this);
                foreach (LegacyPptPackageParts.Part part in parts.PresentationParts) {
                    // A matching MIME type alone does not make an extension part a drawing part.
                    if (!part.Definition.Markup) continue;
                    string partName = part.View.Name;
                    bool drawingPart = IsCustomShowDrawingPart(part.RelationshipType, part.View.ContentType ?? string.Empty);
                    if (IsOverPartLimit(package, partName)) return false;
                    if (package.TryReadUnparsed(partName, out OfficeXmlPullReader reader, out OfficePooledBytes content,
                        processMarkupCompatibility: false)) {
                        using (content) {
                            if (!MayHaveCustomShowLink(reader, showIds)) continue;
                        }
                    }
                    OfficeXmlTree tree = package.GetXml(partName);
                    OfficeXmlNode root = new OfficeXmlNode(tree, tree.Root);
                    PowerPointPartRef owner = PowerPointPartRef.Package(this, partName);
                    var actions = new List<OfficeXmlNode>();
                    var relationships = new HashSet<string>(StringComparer.Ordinal);
                    Dictionary<string, string>? sounds = null;
                    foreach (OfficeXmlNode action in FindCustomShowLinks(root, showIds)) {
                        OfficeXmlNode extension = LinkOpaqueAncestor(action);
                        if (extension.Exists && IsUnknownSlideAction(action, extension)) continue;
                        if (!drawingPart || !IsOwnedSlideLink(action)) return false;

                        string? relationship = action.Attribute(LinkRelationshipNamespace, "id");
                        if (!string.IsNullOrEmpty(relationship) && !PlanOwnedCustomShowRelationship(owner, presentation, relationship!, relationships)) {
                            return false;
                        }
                        foreach (OfficeXmlNode sound in action.Children(LinkDrawingNamespace, "snd")) {
                            string? id = sound.Attribute(LinkRelationshipNamespace, "embed");
                            if (string.IsNullOrEmpty(id) || !owner.TryGetRelationship(id!, out PowerPointRelationship link) ||
                                link.IsExternal || link.TargetPart.IsNone ||
                                OfficeXmlNamespaces.NormalizeRelationshipType(link.Type) != OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio") continue;
                            relationships.Add(id!);
                            (sounds ??= new Dictionary<string, string>(StringComparer.Ordinal))[id!] = link.TargetPart.Name;
                        }
                        actions.Add(action);
                    }
                    if (actions.Count != 0) {
                        (OfficeXmlTree? relationshipTree, List<int>? remove, List<string>? detachedSounds) =
                            PlanUnusedCustomShowRelationships(package, owner, root, actions, relationships, sounds);
                        (edits ??= new List<CustomShowLinkEdit>()).Add(new CustomShowLinkEdit(owner, actions, relationshipTree, remove, detachedSounds));
                    }
                }
                return true;
            } catch (Exception exception) when (exception is InvalidDataException or XmlException or IOException or NotSupportedException) {
                return false;
            }
        }

        private static bool IsCustomShowDrawingPart(string relationshipType, string contentType) => relationshipType switch {
            PowerPointPartRef.SlideRelationshipType => contentType == SlideContentType,
            SlideLayoutRelationshipType => contentType == PowerPointPackageModel.SlideLayoutContentType,
            SlideMasterRelationshipType => contentType == PowerPointPackageModel.SlideMasterContentType,
            NotesSlideRelationshipType => contentType == NotesSlideContentType,
            NotesMasterRelationshipType => contentType == NotesMasterContentType,
            _ => false
        };

        private static bool MayHaveCustomShowLink(OfficeXmlPullReader reader, ICollection<uint> showIds) {
            // The streaming preflight only decides whether to inspect this part. The owned traversal selects its
            // compatibility branches and skips its extensions before it examines actions.
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                if (reader.NamespaceId == LinkDrawingNamespace &&
                    (reader.LocalNameEquals("hlinkClick") || reader.LocalNameEquals("hlinkMouseOver") || reader.LocalNameEquals("hlinkHover")) &&
                    reader.TryGetAttribute(OfficeXmlNamespaces.None, "action", out string action) &&
                    TryParseCustomShowAction(action, out uint id, out _) && showIds.Contains(id)) return true;
            }
            return false;
        }

        private static IEnumerable<OfficeXmlNode> FindCustomShowLinks(OfficeXmlNode root, ICollection<uint> showIds) {
            foreach (OfficeXmlNode link in DrawingContent(root)) {
                if (link.NamespaceId == LinkDrawingNamespace && Array.IndexOf(SlideActionMarkup.Names, link.LocalName) >= 0 &&
                    TryParseCustomShowAction(link.Attribute("action"), out uint id, out _) && showIds.Contains(id)) yield return link;
            }
        }

        private static IEnumerable<OfficeXmlNode> DrawingContent(OfficeXmlNode root) {
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            var pending = new Stack<OfficeXmlNode>();
            PushChildren(root);
            while (pending.Count > 0) {
                OfficeXmlNode node = pending.Pop();
                if (node.LocalName == "extLst") continue;
                if (node.Is(mc, "AlternateContent")) {
                    for (OfficeXmlNode branch = node.LastChild; branch.Exists; branch = branch.PreviousSibling) {
                        if (branch.Is(mc, "Fallback") || branch.Is(mc, "Choice") &&
                            PowerPointMarkupCompatibility.SupportsChoice(branch, OfficeOpenXmlFileFormatVersion.Microsoft365)) {
                            PushChildren(branch);
                        }
                    }
                    continue;
                }
                if (!OfficeXmlNamespaces.IsEcma376(node.NamespaceId)) continue;
                yield return node;
                PushChildren(node);
            }

            void PushChildren(OfficeXmlNode parent) {
                for (OfficeXmlNode child = parent.LastChild; child.Exists; child = child.PreviousSibling) pending.Push(child);
            }
        }

        private static OfficeXmlNode LinkOpaqueAncestor(OfficeXmlNode link) {
            for (OfficeXmlNode parent = link.Parent; parent.Exists; parent = parent.Parent) {
                if (parent.IsExtensionMarkup()) return parent;
            }
            return default;
        }

        private static bool IsUnknownSlideAction(OfficeXmlNode link, OfficeXmlNode extension) {
            // A hyperlink put directly in a slide extension or an alternate slide root has no typed parent.
            // An alternate shape, group or run can contain typed links and needs the original cleanup.
            if (!extension.Parent.Is(LinkPresentationNamespace, "sld") || extension.Parent.Parent.Exists) return false;
            OfficeXmlNode parent = link.Parent;
            if (parent.Parent != extension) return false;
            return extension.Is(LinkPresentationNamespace, "extLst")
                ? parent.Is(LinkPresentationNamespace, "ext")
                : parent.Is(OfficeXmlNamespaces.MarkupCompatibility, "Choice") ||
                  parent.Is(OfficeXmlNamespaces.MarkupCompatibility, "Fallback");
        }

        private static bool IsOwnedSlideLink(OfficeXmlNode link) {
            OfficeXmlNode owner = link.Parent;
            if (owner.Is(LinkPresentationNamespace, "cNvPr")) {
                if (link.LocalName is not ("hlinkClick" or "hlinkHover")) return false;
                OfficeXmlNode shape = owner.Parent.Parent;
                if (IsSlideLinkTree(shape)) {
                    return shape.Child(LinkPresentationNamespace, "nvGrpSpPr").Child(LinkPresentationNamespace, "cNvPr").Equals(owner);
                }
                return PowerPointShape.NonVisualDrawingElement(shape, create: false).Equals(owner) && IsSlideLinkShape(shape);
            }

            if (link.LocalName is not ("hlinkClick" or "hlinkMouseOver")) return false;
            OfficeXmlNode paragraph = owner.Parent;
            if (owner.Is(LinkDrawingNamespace, "defRPr") && paragraph.Parent.Is(LinkDrawingNamespace, "lstStyle")) {
                return paragraph.NamespaceId == LinkDrawingNamespace &&
                    paragraph.LocalName is "defPPr" or "lvl1pPr" or "lvl2pPr" or "lvl3pPr" or "lvl4pPr" or "lvl5pPr" or
                        "lvl6pPr" or "lvl7pPr" or "lvl8pPr" or "lvl9pPr" &&
                    IsSlideLinkTextBody(paragraph.Parent.Parent);
            }
            if ((owner.Is(LinkDrawingNamespace, "rPr") && paragraph.NamespaceId == LinkDrawingNamespace &&
                paragraph.LocalName is "r" or "br" or "fld") ||
                (owner.Is(LinkDrawingNamespace, "defRPr") && paragraph.Is(LinkDrawingNamespace, "pPr"))) {
                paragraph = paragraph.Parent;
            } else if (!owner.Is(LinkDrawingNamespace, "endParaRPr")) {
                return false;
            }
            return paragraph.Is(LinkDrawingNamespace, "p") && IsSlideLinkTextBody(paragraph.Parent);
        }

        private static bool IsSlideLinkTextBody(OfficeXmlNode body) {
            if (body.Is(LinkPresentationNamespace, "txBody")) {
                return body.Parent.Is(LinkPresentationNamespace, "sp") && IsSlideLinkShape(body.Parent);
            }
            if (!body.Is(LinkDrawingNamespace, "txBody")) return false;
            OfficeXmlNode cell = body.Parent;
            OfficeXmlNode row = cell.Parent;
            OfficeXmlNode table = row.Parent;
            OfficeXmlNode data = table.Parent;
            OfficeXmlNode graphic = data.Parent;
            OfficeXmlNode frame = graphic.Parent;
            return cell.Is(LinkDrawingNamespace, "tc") && row.Is(LinkDrawingNamespace, "tr") && table.Is(LinkDrawingNamespace, "tbl") &&
                data.Is(LinkDrawingNamespace, "graphicData") && graphic.Is(LinkDrawingNamespace, "graphic") &&
                frame.Is(LinkPresentationNamespace, "graphicFrame") && IsSlideLinkShape(frame);
        }

        private static bool IsSlideLinkShape(OfficeXmlNode shape) {
            OfficeXmlNode container = LogicalDrawingParent(shape);
            while (container.Is(LinkPresentationNamespace, "grpSp")) container = LogicalDrawingParent(container);
            return IsSlideLinkTree(container);
        }

        private static bool IsSlideLinkTree(OfficeXmlNode tree) =>
            tree.Is(LinkPresentationNamespace, "spTree") && tree.Parent.Is(LinkPresentationNamespace, "cSld") &&
            IsSlideDrawingRoot(tree.Parent.Parent);

        private static bool IsSlideDrawingRoot(OfficeXmlNode root) =>
            root.Parent.IsNone && root.NamespaceId == LinkPresentationNamespace &&
            root.LocalName is "sld" or "sldLayout" or "sldMaster" or "notes" or "notesMaster";

        private static OfficeXmlNode LogicalDrawingParent(OfficeXmlNode node) {
            const int mc = OfficeXmlNamespaces.MarkupCompatibility;
            OfficeXmlNode parent = node.Parent;
            while ((parent.Is(mc, "Choice") || parent.Is(mc, "Fallback")) && parent.Parent.Is(mc, "AlternateContent")) {
                parent = parent.Parent.Parent;
            }
            return parent;
        }

        private static (OfficeXmlTree? Tree, List<int>? Remove, List<string>? DetachedSounds) PlanUnusedCustomShowRelationships(
            OfficeOpcEditablePackage package, PowerPointPartRef owner, OfficeXmlNode root, List<OfficeXmlNode> actions,
            HashSet<string> candidateIds, Dictionary<string, string>? sounds) {
            if (candidateIds.Count == 0) return default;

            // Decoding malformed attributes can fail, so resolve usage before any action, show or slide is removed.
            var removedActions = new HashSet<int>(actions.Select(action => action.Node));
            OfficeXmlTree relationships = package.GetRelationships(owner.Name);
            var remove = new List<int>();
            List<string>? detachedSounds = null;
            foreach (string id in candidateIds) {
                if (PowerPointPartRef.ReferencesRelationship(root, id, removedActions)) continue;
                int node = FindRelationship(relationships, id);
                if (node == OfficeXmlTree.NoNode) continue;
                remove.Add(node);
                if (sounds?.TryGetValue(id, out string? part) == true) (detachedSounds ??= new List<string>()).Add(part);
            }
            return remove.Count == 0 ? default : (relationships, remove, detachedSounds);
        }

        private static bool PlanOwnedCustomShowRelationship(PowerPointPartRef owner, PowerPointPartRef presentation,
            string id, HashSet<string> removeIfUnused) {
            if (!owner.TryGetRelationship(id, out PowerPointRelationship relationship)) return true;
            string type = OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type);
            if (relationship.IsExternal || type == PowerPointPartRef.HyperlinkRelationshipType) {
                // An internal hyperlink is a reference, even when its URI points to a real package part.
                if (!relationship.IsExternal && !relationship.TargetPart.IsNone) return false;
                removeIfUnused.Add(id);
                return true;
            }
            if (type != PowerPointPartRef.SlideRelationshipType) return true;
            if (relationship.TargetPart.Kind != PowerPointPartKind.Slide ||
                presentation.RelationshipIdOf(relationship.TargetPart, PowerPointPartRef.SlideRelationshipType) == null) return false;
            removeIfUnused.Add(id);
            return true;
        }
    }
}
