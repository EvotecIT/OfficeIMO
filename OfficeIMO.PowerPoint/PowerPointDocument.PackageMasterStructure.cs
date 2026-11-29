using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string MasterThemeRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "theme";
        private const string MasterThemeContentType = "application/vnd.openxmlformats-officedocument.theme+xml";

        private PowerPointSlideLayout AddPackageLayout(OfficeOpcEditablePackage package, PowerPointSlideMaster master,
            string name, string layoutType) {
            uint id = NextMasterOrLayoutId();
            string layout = NextLayoutPartName(package);
            OfficeXmlTree tree = OfficeXmlTree.Create(package.Namespaces, OfficeXmlNamespaces.PresentationML, "sldLayout");
            WriteBlankSlide(tree);
            var view = new PSlideLayoutView(tree, tree.Root) { Type = layoutType, Preserve = true, UserDrawn = true };
            view.GetOrAddCSld().Name = name;
            var copy = new CopiedSlidePart(layout, PowerPointPackageModel.SlideLayoutContentType, tree.WriteElement(tree.Root),
                new[] { new CopiedPartRelationship(NewRelationshipId(), SlideMasterRelationshipType, master.PartName, false) });
            return AttachPackageLayout(package, master, layout, id, new[] { copy });
        }

        private PowerPointSlideLayout? TryCopyPackageLayout(OfficeOpcEditablePackage package, PowerPointSlideLayout source) {
            uint id = NextMasterOrLayoutId();
            PowerPointSlideMaster master = source.Master;
            string layout = NextLayoutPartName(package);
            var copies = new List<CopiedSlidePart>();
            if (!PlanLayoutCopy(package, package, source.PartName, layout, master.PartName, copies, markAsUserLayout: true)) return null;
            return AttachPackageLayout(package, master, layout, id, copies);
        }

        private string NextLayoutPartName(OfficeOpcEditablePackage package) =>
            NextPartName(package, PowerPointPackageModel.SlideLayoutContentType,
                PartDirectory(PresentationPartRef.Name) + "slideLayouts/slideLayout", ".xml");

        private PowerPointSlideLayout AttachPackageLayout(OfficeOpcEditablePackage package, PowerPointSlideMaster master,
            string layout, uint id, IReadOnlyList<CopiedSlidePart> copies) {
            string relationship = LegacyPptImportParts.SmallestFreeRelationshipId(package, master.PartName);
            WriteDuplicatedSlideParts(package, copies);
            package.AddRelationship(master.PartName, SlideLayoutRelationshipType, layout, id: relationship);
            PSlideLayoutIdListEntryView entry = new PSlideMasterView(master.Root).GetOrAddSldLayoutIdLst().AddSldLayoutId();
            entry.Id = id;
            entry.RelationshipId = relationship;
            PackageStructureChanged();
            return GetLayout(PowerPointPartRef.Package(this, layout));
        }

        private PowerPointSlideMaster? TryCopyPackageMaster(OfficeOpcEditablePackage target, OfficeOpcEditablePackage source,
            string sourceMaster) {
            if (ReadEditablePackageRelationships(source, sourceMaster, strictXml: true) is not { } sourceLinks) return null;
            uint id = NextMasterOrLayoutId();
            string presentation = PresentationPartRef.Name;
            string master = NextPartName(target, PowerPointPackageModel.SlideMasterContentType,
                PartDirectory(presentation) + "slideMasters/slideMaster", ".xml");
            var relationships = new List<CopiedPartRelationship>();
            var copies = new List<CopiedSlidePart>();
            foreach (OfficeOpcRelationship link in sourceLinks) {
                if (CopyReferenceLink(target, source, link, relationships)) continue;
                if (link.TargetPartName is not { } original || source.GetPartName(original) is not { } part) return null;
                string destination;
                if (link.Type == SlideLayoutRelationshipType) {
                    destination = NextLayoutPartName(target);
                    if (!PlanLayoutCopy(target, source, part, destination, master, copies)) return null;
                } else if (!TryCopyMasterAsset(target, source, master, part, link.Type, copies, out destination)) {
                    return null;
                }
                relationships.Add(new CopiedPartRelationship(link.Id, link.Type, destination, false));
            }

            byte[] masterBytes = source.ReadPartBytes(sourceMaster);
            OfficeXmlTree markup = OfficeXmlTree.Parse(masterBytes, masterBytes.Length, target.Namespaces);
            var root = new OfficeXmlNode(markup, markup.Root);
            if (!root.Is(OfficeXmlNamespaces.PresentationML, "sldMaster")) return null;
            const int p = OfficeXmlNamespaces.PresentationML;
            OfficeXmlNode.ChildList layouts = root.Child(p, "sldLayoutIdLst").Children(p, "sldLayoutId");
            if (uint.MaxValue - id < (uint)layouts.Count)
                throw new InvalidOperationException("The presentation has exhausted the slide master and layout identifier range.");
            uint layoutId = id;
            foreach (OfficeXmlNode entry in layouts) entry.SetUInt32Attribute("id", ++layoutId);

            var used = ReadPackageRelationshipIds(target.GetRelationships(presentation));
            foreach (OfficeXmlNode entry in PresentationPartRef.Root.Child(p, "sldMasterIdLst").Children(p, "sldMasterId")) {
                if (entry.Attribute(OfficeXmlNamespaces.Relationships, "id") is { } existing) used.Add(existing);
            }
            long next = 1;
            string relationship = ReserveSlideRelationshipId(used, ref next);
            copies.Insert(0, new CopiedSlidePart(master, PowerPointPackageModel.SlideMasterContentType, markup.WriteElement(markup.Root), relationships));
            WriteDuplicatedSlideParts(target, copies);
            target.AddRelationship(presentation, SlideMasterRelationshipType, master, id: relationship);
            PSlideMasterIdListEntryView item = new PPresentationView(PresentationPartRef.Root).GetOrAddSldMasterIdLst().AddSldMasterId();
            item.Id = id;
            item.RelationshipId = relationship;
            PackageStructureChanged();
            return GetMaster(PowerPointPartRef.Package(this, master));
        }

        private bool PlanLayoutCopy(OfficeOpcEditablePackage target, OfficeOpcEditablePackage source, string sourceLayout,
            string layout, string master, List<CopiedSlidePart> copies, bool markAsUserLayout = false) {
            if (ReadEditablePackageRelationships(source, sourceLayout, strictXml: true) is not { } links) return false;
            var relationships = new List<CopiedPartRelationship>();
            foreach (OfficeOpcRelationship link in links) {
                if (link.Type == SlideMasterRelationshipType || CopyReferenceLink(target, source, link, relationships)) continue;
                if (link.TargetPartName is not { } original || source.GetPartName(original) is not { } part ||
                    !TryCopyMasterAsset(target, source, layout, part, link.Type, copies, out string destination)) return false;
                relationships.Add(new CopiedPartRelationship(link.Id, link.Type, destination, false));
            }
            relationships.Add(new CopiedPartRelationship(NewRelationshipId(), SlideMasterRelationshipType, master, false));
            byte[] bytes = source.ReadPartBytes(sourceLayout);
            if (markAsUserLayout) {
                OfficeXmlTree tree = OfficeXmlTree.Parse(bytes, bytes.Length, target.Namespaces);
                if (!tree.IsElement(tree.Root, OfficeXmlNamespaces.PresentationML, "sldLayout")) return false;
                _ = new PSlideLayoutView(tree, tree.Root) { Preserve = true, UserDrawn = true };
                bytes = tree.WriteElement(tree.Root);
            }
            copies.Add(new CopiedSlidePart(layout, PowerPointPackageModel.SlideLayoutContentType, bytes, relationships));
            return true;
        }

        private bool TryCopyMasterAsset(OfficeOpcEditablePackage target, OfficeOpcEditablePackage source, string owner,
            string original, string relationship, List<CopiedSlidePart> copies, out string destination) {
            destination = string.Empty;
            if (ReadEditablePackageRelationships(source, original, strictXml: true) is not { Count: 0 } ||
                source.GetContentType(original) is not { } contentType) return false;

            if (relationship == MasterThemeRelationship && contentType == MasterThemeContentType) {
                destination = NextPartName(target, contentType, PartDirectory(owner) + "theme/theme", ".xml");
            } else if (relationship == ImageRelationshipType) {
                string extension = Path.GetExtension(original);
                if (extension.Length == 0) return false;
                destination = NextPartName(target, contentType, PartDirectory(PresentationPartRef.Name) + "media/image", extension);
            } else {
                return false;
            }
            copies.Add(new CopiedSlidePart(destination, contentType, source.ReadPartBytes(original), Array.Empty<CopiedPartRelationship>()));
            return true;
        }

        private static bool CopyReferenceLink(OfficeOpcEditablePackage target, OfficeOpcEditablePackage source,
            OfficeOpcRelationship link, List<CopiedPartRelationship> relationships) {
            if (link.IsExternal || link.Type == HyperlinkRelationshipType) {
                relationships.Add(new CopiedPartRelationship(link.Id, link.Type, link.Target, link.IsExternal));
                return true;
            }
            if (ReferenceEquals(target, source) && IsReferenceRelationship(link.Type) && link.TargetPartName is { } part) {
                relationships.Add(new CopiedPartRelationship(link.Id, link.Type, part, false));
                return true;
            }
            return false;
        }

        private void RemovePackageSurface(OfficeOpcEditablePackage package, PowerPointPartRef parent, PowerPointPartRef child,
            string type, string localName) {
            string id = parent.RelationshipIdOf(child, type)
                ?? throw new InvalidOperationException("The slide master or layout is no longer part of the presentation.");
            const int p = OfficeXmlNamespaces.PresentationML;
            foreach (OfficeXmlNode entry in parent.Root.Child(p, localName + "Lst").Children(p, localName).ToList()) {
                if (entry.Attribute(OfficeXmlNamespaces.Relationships, "id") == id) entry.Remove();
            }
            OfficeXmlTree relationships = package.GetRelationships(parent.Name);
            relationships.Remove(FindRelationship(relationships, id));
            PruneDetachedPartGraph(package, child.Name);
            PackageStructureChanged();
        }

        private static string PartDirectory(string name) => name.Substring(0, name.LastIndexOf('/') + 1);

        private void PackageStructureChanged() {
            _rootedAuthoringTargets = true;
            InvalidatePackageRelationships();
            MarkPackageEdited();
        }
    }
}
