using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private sealed record ImportedPackageLayout(string Source, string Target, string? Name, string? Type);
    private sealed record ImportedPackageMaster(string Part, uint Id, IReadOnlyList<ImportedPackageLayout> Layouts);

    private sealed partial class PackageSlideImportParts {
        internal ImportedPackageMaster? TryPlanMaster(PowerPointPartRef sourceMaster, string presentation,
            IReadOnlyDictionary<string, string> slides, List<CopiedSlidePart> copies, ref uint nextId) {
            const int p = OfficeXmlNamespaces.PresentationML;
            if (!sourceMaster.Root.Is(p, "sldMaster") ||
                ReadEditablePackageRelationships(_source, sourceMaster.Name, strictXml: true) is not { } links) return null;
            string destination = Allocate(PartDirectory(presentation) + "slideMasters/slideMaster", ".xml", PowerPointPackageModel.SlideMasterContentType);
            byte[] markup = _source.ReadPartBytes(sourceMaster.Name);
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, _target.Namespaces);
            var root = new OfficeXmlNode(tree, tree.Root);
            if (ContainsCustomShowAction(root)) return null;
            OfficeXmlNode.ChildList layoutIds = root.Child(p, "sldLayoutIdLst").Children(p, "sldLayoutId");
            foreach (OfficeXmlNode layout in layoutIds) {
                if (nextId != 0 && layout.UInt32Attribute("id") is uint sourceId && sourceId >= nextId)
                    nextId = sourceId == uint.MaxValue ? 0 : sourceId + 1;
            }
            uint id = ReserveMasterOrLayoutId(ref nextId);
            foreach (OfficeXmlNode layout in layoutIds) {
                layout.SetUInt32Attribute("id", ReserveMasterOrLayoutId(ref nextId));
            }

            var relationships = new List<CopiedPartRelationship>();
            var layouts = new List<ImportedPackageLayout>();
            copies.Add(new CopiedSlidePart(destination, PowerPointPackageModel.SlideMasterContentType,
                tree.WriteFragment(tree.Root), relationships));
            var references = new List<CopiedPartRelationship>();
            var hyperlinks = new List<CopiedPartRelationship>();
            var dataReferences = new List<CopiedPartRelationship>();
            foreach (OfficeOpcRelationship link in links) {
                if (CopyReference(link, references, hyperlinks)) continue;
                if (link.TargetPartName is not { } name || _source.GetContentType(name) is not { } contentType) return null;
                if (link.Type == SlideLayoutRelationshipType) {
                    ImportedPackageLayout? layout = TryPlanLayout(name, presentation, destination, slides, copies);
                    if (layout == null) return null;
                    layouts.Add(layout);
                    relationships.Add(new CopiedPartRelationship(link.Id, link.Type, layout.Target, false));
                } else if (!TryPlanSurfaceAsset(destination, link, name, contentType, slides, copies, relationships, dataReferences)) {
                    return null;
                }
            }
            relationships.AddRange(references);
            relationships.AddRange(hyperlinks);
            relationships.AddRange(dataReferences);
            return new ImportedPackageMaster(destination, id, layouts);
        }

        private ImportedPackageLayout? TryPlanLayout(string source, string presentation, string master,
            IReadOnlyDictionary<string, string> slides, List<CopiedSlidePart> copies) {
            const int p = OfficeXmlNamespaces.PresentationML;
            const string type = PowerPointPackageModel.SlideLayoutContentType;
            if (_source.GetContentType(source) != type || ReadEditablePackageRelationships(_source, source, strictXml: true) is not { } links)
                return null;
            byte[] markup = _source.ReadPartBytes(source);
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, _source.Namespaces);
            var root = new OfficeXmlNode(tree, tree.Root);
            if (!root.Is(p, "sldLayout") || ContainsCustomShowAction(root)) return null;
            string destination = Allocate(PartDirectory(presentation) + "slideLayouts/slideLayout", ".xml", type);
            var relationships = new List<CopiedPartRelationship>();
            var references = new List<CopiedPartRelationship>();
            var hyperlinks = new List<CopiedPartRelationship>();
            var dataReferences = new List<CopiedPartRelationship>();
            copies.Add(new CopiedSlidePart(destination, type, markup, relationships));
            foreach (OfficeOpcRelationship link in links) {
                if (CopyReference(link, references, hyperlinks) || link.Type == SlideMasterRelationshipType) continue;
                if (link.TargetPartName is not { } name || _source.GetContentType(name) is not { } contentType ||
                    !TryPlanSurfaceAsset(destination, link, name, contentType, slides, copies, relationships, dataReferences)) return null;
            }
            relationships.AddRange(references);
            relationships.AddRange(hyperlinks);
            relationships.AddRange(dataReferences);
            relationships.Add(new CopiedPartRelationship(NewRelationshipId(), SlideMasterRelationshipType, master, false));
            return new ImportedPackageLayout(source, destination, root.Child(p, "cSld").Attribute("name"), root.Attribute("type"));
        }

        private bool TryPlanSurfaceAsset(string owner, OfficeOpcRelationship link, string part, string type,
            IReadOnlyDictionary<string, string> slides, List<CopiedSlidePart> copies,
            List<CopiedPartRelationship> relationships, List<CopiedPartRelationship> dataReferences) {
            if (link.Type == PowerPointPartRef.SlideRelationshipType) {
                if (!slides.TryGetValue(PartIdentity(part), out string? slide)) return false;
                relationships.Add(new CopiedPartRelationship(link.Id, link.Type, slide, false));
            } else if (IsMediaReferenceType(link.Type)) {
                dataReferences.Add(PlanMediaReference(link, part, type, copies));
            } else {
                if (!TryPlanSlideChild(owner, link, part, type, copies, 0, out CopiedPartRelationship child)) return false;
                relationships.Add(child);
            }
            return true;
        }

        private static uint ReserveMasterOrLayoutId(ref uint nextId) {
            if (nextId == 0)
                throw new InvalidOperationException("The presentation has exhausted the slide master and layout identifier range.");
            uint result = nextId;
            nextId = nextId == uint.MaxValue ? 0 : nextId + 1;
            return result;
        }
    }

    private static bool ContainsCustomShowAction(OfficeXmlNode root) {
        foreach (string localName in SlideActionMarkup.Names) {
            if (root.ContentDescendants(OfficeXmlNamespaces.DrawingML, localName)
                .Any(action => IsCustomShowActionValue(action.Attribute("action")))) return true;
        }
        return false;
    }
}
