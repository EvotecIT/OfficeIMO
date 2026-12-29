using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        private const string ChartExRelationship = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
        private const string ChartColorStyle2012Relationship = "http://schemas.microsoft.com/office/2012/relationships/chartColorStyle";
        private const string Model3DRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/model3d";
        private const string WebExtensionRelationship = "http://schemas.microsoft.com/office/2011/relationships/webextension";
        private const string ActiveXBinaryRelationship = "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary";
        private const string VmlDrawingRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "vmlDrawing";
        private const string VmlDrawingContentType = "application/vnd.openxmlformats-officedocument.vmlDrawing";

        private sealed record CopiedSlidePart(
            string Name, string ContentType, byte[] Bytes, IReadOnlyList<CopiedPartRelationship> Relationships, bool Opaque = false);

        private readonly record struct CopiedPartRelationship(string Id, string Type, string Target, bool External);

        private static List<CopiedSlidePart>? PlanDuplicatedSlideParts(OfficeOpcEditablePackage package, string source, string destination) =>
            PlanDuplicatedPartGraph(package, source, destination, SlideContentType, source);

        private static List<CopiedSlidePart>? PlanDuplicatedPartGraph(OfficeOpcEditablePackage package, string source,
            string destination, string contentType, string? sourceSlide = null) {
            var planned = new List<CopiedSlidePart>();
            var active = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var reserved = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { PartIdentity(destination) };
            var sequences = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var copiedTargets = new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance);
            PackageSlideImportParts? importedAssets = null;
            if (!Plan(source, destination, contentType, 0)) return null;
            importedAssets?.RetargetOpaqueHyperlinks(new Dictionary<string, string>(OfficeAsciiIgnoreCaseComparer.Instance) {
                [PartIdentity(source)] = destination
            });
            return planned;

            bool Plan(string original, string target, string contentType, int depth) {
                if (depth >= MaxPartCloneDepth || !active.Add(PartIdentity(original))) return false;
                try {
                    IReadOnlyList<OfficeOpcRelationship>? edges = ReadEditablePackageRelationships(package, original, strictXml: true);
                    if (edges == null) return false;
                    var relationships = new List<CopiedPartRelationship>();
                    planned.Add(new CopiedSlidePart(target, contentType, package.ReadPartBytesForSave(original), relationships));
                    var references = new List<CopiedPartRelationship>();
                    var hyperlinks = new List<CopiedPartRelationship>();
                    var media = new List<CopiedPartRelationship>();
                    string? replacedBacklink = sourceSlide == null ? null : FindNotesBacklink(package, original, contentType, sourceSlide, edges);
                    foreach (OfficeOpcRelationship edge in edges) {
                        if (edge.Type == HyperlinkRelationshipType) {
                            hyperlinks.Add(new CopiedPartRelationship(edge.Id, edge.Type, edge.Target, edge.IsExternal));
                            continue;
                        }
                        if (edge.IsExternal) {
                            references.Add(new CopiedPartRelationship(edge.Id, edge.Type, edge.Target, true));
                            continue;
                        }
                        if (edge.Id == replacedBacklink) continue;
                        if (edge.TargetPartName is not { } originalRelated || package.GetPartName(originalRelated) is not { } relatedName ||
                            package.GetContentType(relatedName) is not { } relatedType) return false;

                        // Duplicating within one package retains the media part, even when audio and media both refer to it.
                        if (IsMediaReferenceType(edge.Type)) {
                            media.Add(new CopiedPartRelationship(edge.Id, edge.Type, relatedName, false));
                            continue;
                        }
                        string relatedTarget = relatedName;
                        string identity = PartIdentity(relatedName);
                        if (copiedTargets.TryGetValue(identity, out string? copiedName)) {
                            relatedTarget = copiedName;
                        } else if (!SharesPart(edge.Type)) {
                            if (!TryGetDuplicatedPartStem(target, edge.Type, relatedType, out string stem, out string extension)) {
                                importedAssets ??= new PackageSlideImportParts(package, package, includeLinkedSlides: false,
                                    strictSource: false, reservedClearedSlideTargets: null);
                                if (!importedAssets.TryPlanSlideChild(target, edge, relatedName, relatedType, planned, depth + 1,
                                    out CopiedPartRelationship copied)) return false;
                                relatedTarget = copied.Target;
                            } else {
                                if (!sequences.TryGetValue(relatedType, out int index)) index = package.CountParts(relatedType, includeDeleted: false);
                                do {
                                    index++;
                                    relatedTarget = stem + index.ToString(CultureInfo.InvariantCulture) + extension;
                                } while (package.PartExists(relatedTarget) ||
                                    package.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(relatedTarget)) || !reserved.Add(PartIdentity(relatedTarget)));
                                sequences[relatedType] = index;
                                if (!Plan(relatedName, relatedTarget, relatedType, depth + 1)) return false;
                            }
                            copiedTargets.Add(identity, relatedTarget);
                        }
                        relationships.Add(new CopiedPartRelationship(edge.Id, edge.Type, relatedTarget, false));
                    }
                    relationships.AddRange(references);
                    relationships.AddRange(hyperlinks);
                    relationships.AddRange(media);
                    if (replacedBacklink != null) relationships.Add(new CopiedPartRelationship(replacedBacklink,
                        PowerPointPartRef.SlideRelationshipType, destination, false));
                    return true;
                } finally {
                    active.Remove(PartIdentity(original));
                }
            }
        }

        internal Func<string>? PlanDuplicatedDrawingPayload(PowerPointPartRef owner, string relationshipId, bool isChart) {
            if (EditablePackage is not { } package ||
                !owner.TryGetRelationship(relationshipId, out PowerPointRelationship original)) return null;
            if (!isChart && original.IsExternal) {
                return () => {
                    string id = package.AddRelationship(owner.Name, original.Type, original.Target, external: true);
                    PackageStructureChanged();
                    return id;
                };
            }
            if (original.IsExternal || original.TargetPart.ContentType is not { } contentType) return null;
            string type = isChart ? AuthoredChartRelationship : EmbeddedObjectRelationshipType;
            if (!isChart && OfficeXmlNamespaces.NormalizeRelationshipType(original.Type) == PowerPointChartPart.PackageRelationshipType) {
                type = PowerPointChartPart.PackageRelationshipType;
            } else if (OfficeXmlNamespaces.NormalizeRelationshipType(original.Type) != type) return null;
            if (!TryGetDuplicatedPartStem(owner.Name, type, contentType, out string stem, out string extension)) return null;
            string destination = isChart ? NextPartName(package, contentType, stem, extension)
                : UniquePartName(package, contentType, stem + extension);
            List<CopiedSlidePart>? copies = PlanDuplicatedPartGraph(package, original.TargetPart.Name, destination, contentType);
            if (copies == null) return null;
            return () => {
                string id = isChart ? LegacyPptImportParts.SmallestFreeRelationshipId(package, owner.Name) : OfficeOpcEditablePackage.RandomRelationshipId();
                WriteDuplicatedSlideParts(package, copies);
                package.AddRelationship(owner.Name, type, destination, id: id);
                RememberOpaqueCopies(copies);
                PackageStructureChanged();
                return id;
            };
        }

        /// <summary>Gives a copied diagram frame its own parts, with its stored drawing.</summary>
        internal void CopyDiagramParts(PowerPointPartRef owner, OfficeXmlNode ids) {
            if (EditablePackage is not { } package) return;
            foreach (string name in new[] { "lo", "qs", "cs", "dm" }) {
                if (ids.Attribute(OfficeXmlNamespaces.Relationships, name) is { } id && Copy(id) is { } copy)
                    ids.SetAttribute(OfficeXmlNamespaces.Relationships, name, copy.Id);
            }
            if (ids.Attribute(OfficeXmlNamespaces.Relationships, "dm") is { } dataId && owner.TryGetRelationship(dataId, out PowerPointRelationship data) && !data.IsExternal) {
                PowerPointPartRef model = data.TargetPart;
                foreach (OfficeXmlNode extension in model.Root.Children().ToList().Where(child => child.LocalName == "extLst")
                             .SelectMany(list => list.Children().ToList()).SelectMany(item => item.Children().ToList())) {
                    if (extension.LocalName != "dataModelExt" || extension.Attribute("relId") is not { Length: > 0 } drawing || Copy(drawing) is not { } copy) continue;
                    extension.SetAttribute("relId", copy.Id);
                    model.MarkEdited();
                }
            }
            PackageStructureChanged();

            PowerPointRelationship? Copy(string id) {
                if (!owner.TryGetRelationship(id, out PowerPointRelationship original) || original.IsExternal || original.TargetPart.ContentType is not { } type) return null;
                string source = original.TargetPart.Name;
                string destination = NextPartName(package, type, source.Substring(0, source.LastIndexOf('/') + 1) + Path.GetFileNameWithoutExtension(source).TrimEnd("0123456789".ToCharArray()), ".xml");
                List<CopiedSlidePart> copies = PlanDuplicatedPartGraph(package, source, destination, type)
                    ?? throw new InvalidDataException("The parts of the diagram could not be copied.");
                WriteDuplicatedSlideParts(package, copies);
                RememberOpaqueCopies(copies);
                string copyId = package.AddRelationship(owner.Name, original.Type, destination, id: OfficeOpcEditablePackage.RandomRelationshipId());
                return owner.TryGetRelationship(copyId, out PowerPointRelationship copy) ? copy : null;
            }
        }

        private void RememberOpaqueCopies(IReadOnlyList<CopiedSlidePart> copies) {
            if (!_strictSource) return;
            foreach (CopiedSlidePart copy in copies) {
                if (!copy.Opaque) continue;
                (_opaqueCopiedPartNames ??= new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance))
                    .Add(PartIdentity(copy.Name));
            }
        }

        private static bool SharesPart(string relationship) => relationship is SlideLayoutRelationshipType
            or ImageRelationshipType or PowerPointPartRef.SlideRelationshipType
            or OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesMaster";

        private static string? FindNotesBacklink(OfficeOpcEditablePackage package, string name, string contentType,
            string sourceSlide, IReadOnlyList<OfficeOpcRelationship> relationships) {
            if (contentType != NotesSlideContentType) return null;
            OfficeXmlTree notes = package.GetXml(name);
            var root = new OfficeXmlNode(notes, notes.Root);
            foreach (OfficeOpcRelationship edge in relationships) {
                if (edge.Type == PowerPointPartRef.SlideRelationshipType && edge.TargetPartName is { } target &&
                    string.Equals(PartIdentity(target), PartIdentity(sourceSlide), StringComparison.OrdinalIgnoreCase) &&
                    !PowerPointPartRef.ReferencesRelationship(root, edge.Id)) return edge.Id;
            }
            return null;
        }

        private static bool TryGetDuplicatedPartStem(string owner, string relationship, string contentType, out string stem, out string extension) {
            const string r = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix;
            string directory = PartDirectory(owner);
            extension = ".xml";
            switch (relationship) {
                case NotesSlideRelationshipType:
                    stem = directory.Substring(0, directory.LastIndexOf('/', directory.Length - 2) + 1) + "notesSlides/notesSlide";
                    return true;
                case ClassicCommentsRelationship:
                case ModernReviewCommentsRelationship:
                    stem = PartDirectory(directory.TrimEnd('/')) + (relationship == ClassicCommentsRelationship
                        ? "comments/comment" : "comments/modernComment");
                    return true;
                case AuthoredChartRelationship:
                    stem = directory + "charts/chart";
                    return true;
                case ChartExRelationship when contentType == "application/vnd.ms-office.chartex+xml":
                    stem = PartDirectory(directory.TrimEnd('/')) + "charts/chartEx";
                    return true;
                case PowerPointChartPart.ChartStyleRelationshipType:
                    stem = directory + "style";
                    return true;
                case ChartColorStyleRelationship:
                case ChartColorStyle2012Relationship when contentType == ChartColorStyleContentType:
                    stem = directory + "colors";
                    return true;
                case r + "chartUserShapes" when contentType == "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml":
                    stem = directory + "drawing";
                    return true;
                case r + "themeOverride" when MatchesSubtypeSavePart(relationship, contentType):
                    stem = directory + "themeOverride";
                    return true;
                case VmlDrawingRelationshipType when contentType == VmlDrawingContentType:
                    stem = PartDirectory(directory.TrimEnd('/')) + "drawings/vmlDrawing";
                    extension = ".vml";
                    return true;
                case r + "customXml" when contentType == "application/inkml+xml":
                    stem = PartDirectory(directory.TrimEnd('/')) + "ink/ink";
                    return true;
                case r + "customXml":
                    stem = "/customXml/item";
                    return true;
                case r + "customXmlProps" when contentType == "application/vnd.openxmlformats-officedocument.customXmlProperties+xml":
                    stem = directory + "itemProps";
                    return true;
                case Model3DRelationship when contentType == "model/gltf-binary":
                    stem = "/ppt/media/model3d";
                    extension = ".glb";
                    return true;
                case WebExtensionRelationship when contentType == "application/vnd.ms-office.webextension+xml":
                    stem = PartDirectory(directory.TrimEnd('/')) + "webextensions/webextension";
                    return true;
                case r + "control" when contentType == "application/vnd.ms-office.activeX+xml":
                    stem = PartDirectory(directory.TrimEnd('/')) + "activeX/activeX";
                    return true;
                case ActiveXBinaryRelationship when contentType == "application/vnd.ms-office.activeX":
                    stem = PartDirectory(directory.TrimEnd('/')) + "activeX/activeX";
                    extension = ".bin";
                    return true;
                case PowerPointChartPart.PackageRelationshipType:
                    stem = directory + "embeddings/package";
                    extension = ".bin";
                    return true;
                case EmbeddedObjectRelationshipType:
                    stem = directory + "embeddings/embeddedObject";
                    extension = ".bin";
                    return true;
                default:
                    stem = string.Empty;
                    return false;
            }
        }

        private static void WriteDuplicatedSlideParts(OfficeOpcEditablePackage package, IReadOnlyList<CopiedSlidePart> parts) {
            var created = new List<string>(parts.Count);
            try {
                foreach (CopiedSlidePart part in parts) {
                    string extension = Path.GetExtension(part.Name);
                    if (extension.Length > 1 && (string.Equals(extension, ".bin", StringComparison.OrdinalIgnoreCase) ||
                        part.ContentType.StartsWith("image/", StringComparison.Ordinal) ||
                        part.Name.StartsWith("/media/mediadata", StringComparison.Ordinal))) {
                        package.AddDefaultContentType(extension.Substring(1), part.ContentType);
                        package.CreateBinaryPart(part.Name, null, part.Bytes);
                        if (package.GetContentType(part.Name) != part.ContentType) package.SetOverride(part.Name, part.ContentType);
                    } else {
                        package.CreateBinaryPart(part.Name, part.ContentType, part.Bytes);
                    }
                    created.Add(part.Name);
                }
                foreach (CopiedSlidePart part in parts) {
                    foreach (CopiedPartRelationship relation in part.Relationships) {
                        package.AddRelationship(part.Name, relation.Type, relation.Target, relation.External, relation.Id);
                    }
                }
            } catch {
                foreach (string part in created) {
                    package.DeletePart(OfficeOpcPartNames.GetRelationshipsPartName(part));
                    package.DeletePart(part);
                }
                throw;
            }
        }
    }
}
