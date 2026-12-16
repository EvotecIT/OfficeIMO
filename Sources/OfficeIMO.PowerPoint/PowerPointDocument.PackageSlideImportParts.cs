using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private sealed partial class PackageSlideImportParts {
        private readonly OfficeOpcEditablePackage _target;
        private readonly OfficeOpcEditablePackage _source;
        private readonly bool _includeLinkedSlides;
        private readonly bool _strictSource;
        private readonly HashSet<string> _reserved = new(OfficeAsciiIgnoreCaseComparer.Instance);
        private readonly HashSet<string> _activeParts = new(OfficeAsciiIgnoreCaseComparer.Instance);
        private readonly Dictionary<string, int> _sequences = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _media = new(OfficeAsciiIgnoreCaseComparer.Instance);
        private readonly Dictionary<string, string> _opaqueParts = new(OfficeAsciiIgnoreCaseComparer.Instance);
        private List<(string Owner, string Target, List<CopiedPartRelationship> Links, int Index)>? _opaqueHyperlinks;
        private static readonly OfficePackageSecurityOptions OpaquePartLimits = OfficePackageSecurityOptions.SecureDefaults;
        private int _opaqueRelationshipCount;
        private long _opaquePartBytes;

        internal (string Part, string Relationship)? PlannedNotesMaster { get; private set; }
        internal (string Part, string Relationship)? PlannedPresentationTheme { get; private set; }

        internal PackageSlideImportParts(OfficeOpcEditablePackage target, OfficeOpcEditablePackage source,
            bool includeLinkedSlides, bool strictSource, HashSet<string>? reservedClearedSlideTargets) {
            _target = target;
            _source = source;
            _includeLinkedSlides = includeLinkedSlides;
            _strictSource = strictSource;
            if (reservedClearedSlideTargets != null) _reserved.UnionWith(reservedClearedSlideTargets);
        }

        internal string Allocate(string stem, string extension, string contentType, bool allowUnnumbered = false) {
            if (!_sequences.TryGetValue(contentType, out int next)) next = _target.CountParts(contentType, includeDeleted: false);
            string part;
            do {
                next++;
                part = stem + (allowUnnumbered && next == 1 ? string.Empty : next.ToString(CultureInfo.InvariantCulture)) + extension;
            } while (_target.PartExists(part) || _target.PartExists(OfficeOpcPartNames.GetRelationshipsPartName(part)) || !_reserved.Add(PartIdentity(part)));
            _sequences[contentType] = next;
            return part;
        }

        internal bool TryPlanSlide(PackageSlideImportSource entry, IReadOnlyDictionary<string, string> slides,
            List<CopiedSlidePart> copies, OfficeOpenXmlFileFormatVersion? compatibilityTarget) {
            string part = slides[PartIdentity(entry.Source)];
            var relationships = new List<CopiedPartRelationship> {
                new(entry.LayoutRelationship, SlideLayoutRelationshipType, entry.Layout!, false)
            };
            var references = new List<CopiedPartRelationship>();
            var hyperlinks = new List<CopiedPartRelationship>();
            var dataReferences = new List<CopiedPartRelationship>();
            OfficeOpcRelationship? notes = null;
            HashSet<string>? omittedSlideLinks = null;
            foreach (OfficeOpcRelationship edge in entry.Relationships) {
                if (edge.Type == SlideLayoutRelationshipType && !edge.IsExternal) {
                    if (edge.Id != entry.LayoutRelationship) return false;
                    continue;
                }
                if (edge.Type == NotesSlideRelationshipType && !edge.IsExternal) {
                    if (notes != null) return false;
                    notes = edge;
                    continue;
                }
                if (CopyReference(edge, references, hyperlinks)) continue;
                if (edge.TargetPartName is not { } related || _source.GetPartName(related) is not { } original ||
                    _source.GetContentType(original) is not { } contentType) return false;
                if (IsMediaReferenceType(edge.Type)) {
                    dataReferences.Add(PlanMediaReference(edge, original, contentType, copies));
                    continue;
                }
                if (edge.Type == PowerPointPartRef.SlideRelationshipType) {
                    if (!PlanSlideTarget(edge, original, slides, relationships, ref omittedSlideLinks)) return false;
                    continue;
                }
                if (!TryPlanSlideChild(part, edge, original, contentType, copies, 0, out CopiedPartRelationship link)) return false;
                relationships.Add(link);
            }
            relationships.AddRange(references);
            relationships.AddRange(hyperlinks);
            relationships.AddRange(dataReferences);
            if (notes is { } note && !TryPlanNotes(part, note, slides, copies, relationships)) return false;
            byte[] markup = ReadImportPart(entry.Source);
            if (compatibilityTarget.HasValue || entry.LegacyHidden.HasValue) {
                OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, _source.Namespaces);
                int version = tree.Version;
                if (compatibilityTarget is { } target) PowerPointMarkupCompatibility.Process(tree, target);
                if (entry.LegacyHidden is { } hidden) {
                    new OfficeXmlNode(tree, tree.Root).SetBooleanAttribute("show", hidden ? false : null);
                }
                if (version != tree.Version) {
                    using var output = new MemoryStream();
                    var writer = new OfficeXmlUtf8Writer { Target = output };
                    tree.WriteTo(writer);
                    writer.Flush();
                    markup = output.ToArray();
                }
            }
            if (omittedSlideLinks != null) markup = RemoveExportedSlideLinks(markup, _source.Namespaces, omittedSlideLinks);
            copies.Add(new CopiedSlidePart(part, SlideContentType, markup, relationships));
            return true;
        }

        private bool PlanSlideTarget(OfficeOpcRelationship edge, string original, IReadOnlyDictionary<string, string> imported,
            List<CopiedPartRelationship> relationships, ref HashSet<string>? omittedSlideLinks) {
            if (imported.TryGetValue(PartIdentity(original), out string? destination)) {
                relationships.Add(new CopiedPartRelationship(edge.Id, edge.Type, destination, false));
                return true;
            }
            if (_includeLinkedSlides) return false;
            (omittedSlideLinks ??= new HashSet<string>(StringComparer.Ordinal)).Add(edge.Id);
            return true;
        }

        private CopiedPartRelationship PlanMediaReference(OfficeOpcRelationship edge, string source, string contentType,
            List<CopiedSlidePart> copies) {
            string identity = PartIdentity(source);
            if (!_media.TryGetValue(identity, out string? cloned)) {
                cloned = Allocate("/media/mediadata", DefaultReplacementMediaExtension(contentType), contentType, allowUnnumbered: true);
                _media.Add(identity, cloned);
                copies.Add(new CopiedSlidePart(cloned, contentType, _source.ReadPartBytes(source), Array.Empty<CopiedPartRelationship>()));
            }
            return new CopiedPartRelationship(edge.Id, edge.Type, cloned, false);
        }

        private static bool CopyReference(OfficeOpcRelationship edge, List<CopiedPartRelationship> references,
            List<CopiedPartRelationship> hyperlinks) {
            var link = new CopiedPartRelationship(edge.Id, edge.Type, edge.Target, edge.IsExternal);
            if (edge.Type == HyperlinkRelationshipType) hyperlinks.Add(link);
            else if (edge.IsExternal) references.Add(link);
            else return false;
            return true;
        }

        private bool TryPlanNotes(string slide, OfficeOpcRelationship note, IReadOnlyDictionary<string, string> slides,
            List<CopiedSlidePart> copies, List<CopiedPartRelationship> related) {
            if (note.TargetPartName is not { } source || _source.GetContentType(source) != NotesSlideContentType ||
                !TryGetDuplicatedPartStem(slide, NotesSlideRelationshipType, NotesSlideContentType, out string stem, out string suffix) ||
                ReadEditablePackageRelationships(_source, source, strictXml: true) is not { } sourceLinks ||
                ResolveNotesMaster(copies) is not { } notesMaster) return false;
            string part = Allocate(stem, suffix, NotesSlideContentType);
            byte[] markup = ReadImportPart(source);
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, _source.Namespaces);
            var root = new OfficeXmlNode(tree, tree.Root);
            if (!root.Is(OfficeXmlNamespaces.PresentationML, "notes")) return false;
            var links = new List<CopiedPartRelationship>();
            int copyIndex = copies.Count;
            copies.Add(new CopiedSlidePart(part, NotesSlideContentType, markup, links));
            HashSet<string>? omittedSlideLinks = null;
            var references = new List<CopiedPartRelationship>();
            var hyperlinks = new List<CopiedPartRelationship>();
            var dataReferences = new List<CopiedPartRelationship>();
            foreach (OfficeOpcRelationship link in sourceLinks) {
                if (CopyReference(link, references, hyperlinks) || link.Type == NotesMasterRelationshipType) continue;
                if (link.TargetPartName is not { } original || _source.GetContentType(original) is not { } contentType) return false;
                if (link.Type == PowerPointPartRef.SlideRelationshipType) {
                    if (!PlanSlideTarget(link, original, slides, links, ref omittedSlideLinks)) return false;
                } else if (IsMediaReferenceType(link.Type)) {
                    dataReferences.Add(PlanMediaReference(link, original, contentType, copies));
                } else {
                    if (!TryPlanSlideChild(part, link, original, contentType, copies, 0, out CopiedPartRelationship copy)) return false;
                    links.Add(copy);
                }
            }
            links.AddRange(references);
            links.AddRange(hyperlinks);
            links.Add(new CopiedPartRelationship(OfficeOpcEditablePackage.RandomRelationshipId(), NotesMasterRelationshipType, notesMaster, false));
            links.AddRange(dataReferences);
            long cursor = 1;
            string id = ReserveSlideRelationshipId(new HashSet<string>(related.Select(link => link.Id), StringComparer.Ordinal), ref cursor);
            related.Add(new CopiedPartRelationship(id, NotesSlideRelationshipType, part, false));
            if (omittedSlideLinks != null) {
                copies[copyIndex] = copies[copyIndex] with { Bytes = RemoveExportedSlideLinks(markup, _source.Namespaces, omittedSlideLinks) };
            }
            return true;
        }

        private string? ResolveNotesMaster(List<CopiedSlidePart> copies) {
            if (PlannedNotesMaster is { } planned) return planned.Part;
            if (PackageSlideList.ReadPresentation(_target) is not { } presentation) return null;
            string? existing = FirstRelated(_target, presentation.Main, NotesMasterRelationshipType, out _);
            if (existing != null) return existing;
            if (HasRelationshipOfType(_target, presentation.Main, NotesMasterRelationshipType)) return null;
            byte[]? themeContent = ReadNotesMasterTheme(_target, presentation.Main, out bool addPresentationTheme);
            if (themeContent == null) return null;

            string master = Allocate("/ppt/notesMasters/notesMaster", ".xml", NotesMasterContentType);
            string theme = Allocate(PartDirectory(master) + "theme/theme", ".xml", ThemeContentType);
            copies.Add(new CopiedSlidePart(master, NotesMasterContentType, CreateDefaultNotesMaster(), new[] {
                new CopiedPartRelationship(OfficeOpcEditablePackage.RandomRelationshipId(), MasterThemeRelationship, theme, false)
            }));
            copies.Add(new CopiedSlidePart(theme, ThemeContentType, themeContent, Array.Empty<CopiedPartRelationship>()));
            PlannedNotesMaster = (master, OfficeOpcEditablePackage.RandomRelationshipId());
            if (addPresentationTheme) {
                string part = Allocate(PartDirectory(presentation.Main) + "theme/theme", ".xml", ThemeContentType);
                copies.Add(new CopiedSlidePart(part, ThemeContentType, themeContent, Array.Empty<CopiedPartRelationship>()));
                PlannedPresentationTheme = (part, OfficeOpcEditablePackage.RandomRelationshipId());
            }
            return master;
        }

        internal bool TryPlanSlideChild(string owner, OfficeOpcRelationship edge, string original, string type,
            List<CopiedSlidePart> copies, int depth, out CopiedPartRelationship copy, bool opaqueParent = false) {
            copy = default;
            string identity = PartIdentity(original);
            bool opaque = opaqueParent || IsVendorPartRelationship(edge.Type, type) ||
                (edge.Type == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "slideUpdateInfo" &&
                    type == "application/vnd.openxmlformats-officedocument.presentationml.slideUpdateInfo+xml");
            if (depth >= MaxPartCloneDepth || !_activeParts.Add(identity)) {
                if (opaque) throw new InvalidDataException("The vendor part graph is too deep or contains a cycle.");
                return false;
            }
            try {
                if (opaque && _opaqueParts.TryGetValue(identity, out string? existing)) {
                    copy = new CopiedPartRelationship(edge.Id, edge.Type, existing, false);
                    return true;
                }
                return TryPlanSlideChildContent(owner, edge, original, type, copies, depth, opaque, out copy);
            } finally {
                _activeParts.Remove(identity);
            }
        }

        private bool TryPlanSlideChildContent(string owner, OfficeOpcRelationship edge, string original, string type,
            List<CopiedSlidePart> copies, int depth, bool opaque, out CopiedPartRelationship copy) {
            copy = default;
            if (opaque) EnsureOpaqueRelationshipBudget(original);
            if (ReadEditablePackageRelationships(_source, original, strictXml: true) is not { } sourceLinks) return false;

            string part;
            string? diagramStem = opaque ? null : GetSmartArtPartStem(edge.Type, type);
            if (opaque) {
                // Retain the relationship ID since opaque XML or binary content may refer to it.
                string id = XmlConvert.VerifyNCName(edge.Id);
                part = Allocate(PartDirectory(owner) + "udata/data", id, type, allowUnnumbered: true);
            } else if (edge.Type == ImageRelationshipType && type.StartsWith("image/", StringComparison.OrdinalIgnoreCase)) {
                string extension = type switch {
                    "image/x-emf" => ".emf",
                    "image/x-wmf" => ".wmf",
                    "image/x-pcx" => ".pcx",
                    "image/x-icon" => ".ico",
                    "image/jp2" => ".jp2",
                    _ => OfficeImageInfo.GetDefaultExtension(OfficeImageInfo.FromContentType(type))
                };
                if (extension.Length < 2) return false;
                part = Allocate("/ppt/media/image", extension, type, allowUnnumbered: true);
            } else if (edge.Type == MasterThemeRelationship && type == MasterThemeContentType) {
                part = Allocate(PartDirectory(owner) + "theme/theme", ".xml", type);
            } else if (edge.Type == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "tags" && MatchesSubtypeSavePart(edge.Type, type)) {
                part = Allocate(PartDirectory(owner) + "tags/tag", ".xml", type);
            } else if (edge.Type == PowerPointSmartArt.DiagramDrawingRelationshipType && MatchesSubtypeSavePart(edge.Type, type)) {
                string directory = PartDirectory(PartDirectory(owner).TrimEnd('/')) + "diagrams/";
                part = Allocate(directory + "drawing", ".xml", type, allowUnnumbered: true);
            } else if (diagramStem != null) {
                string directory = PartDirectory(PartDirectory(owner).TrimEnd('/')) + "graphics/";
                part = Allocate(directory + diagramStem, ".xml", type);
            } else if (TryGetDuplicatedPartStem(owner, edge.Type, type, out string stem, out string suffix) &&
                edge.Type is not NotesSlideRelationshipType) {
                bool unnumbered = suffix == ".bin" ||
                    edge.Type is PowerPointChartPart.ChartStyleRelationshipType or ChartColorStyleRelationship
                        or ChartColorStyle2012Relationship or ModernReviewCommentsRelationship;
                part = Allocate(stem, suffix, type, allowUnnumbered: unnumbered);
            } else {
                return false;
            }
            byte[] markup = opaque ? ReadOpaquePart(original, part, sourceLinks.Count) : ReadImportPart(original);
            if (diagramStem != null) {
                var diagram = OfficeXmlTree.Parse(markup, markup.Length, _source.Namespaces);
                int version = diagram.Version;
                RemoveDrawingIndentation(diagram);
                if (diagram.Version != version) markup = diagram.WriteFragment(diagram.Root);
            }
            var relationships = new List<CopiedPartRelationship>();
            copies.Add(new CopiedSlidePart(part, type, markup, relationships, Opaque: opaque));
            var hyperlinks = new List<CopiedPartRelationship>();
            foreach (OfficeOpcRelationship link in sourceLinks) {
                CopyReference(link, relationships, hyperlinks);
            }
            int hyperlinkStart = relationships.Count;
            relationships.AddRange(hyperlinks);
            if (opaque) {
                string relationshipPart = OfficeOpcPartNames.GetRelationshipsPartName(original);
                for (int index = 0; index < hyperlinks.Count; index++) {
                    CopiedPartRelationship link = hyperlinks[index];
                    if (link.External || OfficeOpcPartNames.ResolveRelationshipTarget(relationshipPart, link.Target) is not { } target) continue;
                    (_opaqueHyperlinks ??= new()).Add((part, PartIdentity(target), relationships, hyperlinkStart + index));
                }
            }
            foreach (OfficeOpcRelationship link in sourceLinks) {
                if (link.IsExternal || link.Type == HyperlinkRelationshipType) continue;
                if (link.TargetPartName is not { } child || _source.GetContentType(child) is not { } childType ||
                    !TryPlanSlideChild(part, link, child, childType, copies, depth + 1, out CopiedPartRelationship connection, opaque)) return false;
                relationships.Add(connection);
            }
            copy = new CopiedPartRelationship(edge.Id, edge.Type, part, false);
            return true;
        }

        private void EnsureOpaqueRelationshipBudget(string owner) {
            string part = OfficeOpcPartNames.GetRelationshipsPartName(owner);
            if (!_source.PartExists(part)) return;
            long maxCharacters = OpaquePartLimits.MaxXmlCharactersInPart;
            if (_source.TryGetStoredLength(part, out long length) && length > OpaquePartLimits.MaxPartUncompressedBytes) {
                throw new InvalidDataException("The vendor relationship part exceeds its decoded size limit.");
            }
            int remaining = OpaquePartLimits.MaxRelationships - _opaqueRelationshipCount;
            const string packageNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
            using Stream stream = _source.OpenPartContentStream(part, default);
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = maxCharacters
            });
            while (reader.Read()) {
                if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1 &&
                    reader.LocalName == "Relationship" && reader.NamespaceURI == packageNamespace && --remaining < 0) {
                    throw new InvalidDataException("The vendor part graph exceeds the supported number of relationships.");
                }
            }
        }

        private byte[] ReadOpaquePart(string source, string destination, int relationships) {
            if (_opaqueParts.Count >= OpaquePartLimits.MaxPartCount ||
                relationships > OpaquePartLimits.MaxRelationships - _opaqueRelationshipCount) {
                throw new InvalidDataException("The vendor part graph exceeds the supported number of parts or relationships.");
            }
            long remaining = Math.Min(OpaquePartLimits.MaxPartUncompressedBytes,
                OpaquePartLimits.MaxTotalUncompressedBytes - _opaquePartBytes);
            if (remaining <= 0) throw new InvalidDataException("The vendor part graph exceeds its decoded size limit.");
            using Stream input = _source.OpenPartContentStream(source, default);
            byte[] markup = OfficeStreamReader.ReadAllBytes(input, remaining);
            _opaquePartBytes += markup.LongLength;
            _opaqueRelationshipCount += relationships;
            _opaqueParts.Add(PartIdentity(source), destination);
            return markup;
        }

        internal void RetargetOpaqueHyperlinks(IReadOnlyDictionary<string, string> importedSlides) {
            if (_opaqueHyperlinks == null) return;
            foreach (var link in _opaqueHyperlinks) {
                if (!_opaqueParts.TryGetValue(link.Target, out string? destination) &&
                    !importedSlides.TryGetValue(link.Target, out destination)) continue;
                CopiedPartRelationship previous = link.Links[link.Index];
                string target = previous.Target.StartsWith("/", StringComparison.Ordinal) ? destination :
                    OfficeOpcPartNames.GetRelativeTarget(link.Owner, destination);
                int suffix = previous.Target.IndexOfAny(new[] { '?', '#' });
                if (suffix >= 0) target += previous.Target.Substring(suffix);
                link.Links[link.Index] = previous with { Target = target };
            }
        }

        private static bool IsVendorPartRelationship(string type, string contentType) =>
            !type.StartsWith(OfficeXmlNamespaces.TransitionalRelationshipTypePrefix, StringComparison.Ordinal) &&
            !type.StartsWith("http://schemas.microsoft.com/office/", StringComparison.Ordinal) &&
            !MatchesSubtypeSavePart(type, contentType) && MatchesSubtypeSavePart(type, contentType, allowUnknown: true);

        private static string? GetSmartArtPartStem(string relationshipType, string contentType) {
            const string diagram = "application/vnd.openxmlformats-officedocument.drawingml.diagram";
            return (relationshipType, contentType) switch {
                (PowerPointSmartArt.DiagramLayoutRelationshipType, diagram + "Layout+xml") => "layout",
                (PowerPointSmartArt.DiagramColorsRelationshipType, diagram + "Colors+xml") => "colors",
                (PowerPointSmartArt.DiagramQuickStyleRelationshipType, diagram + "Style+xml") => "quickStyle",
                (PowerPointSmartArt.DiagramDataRelationshipType, diagram + "Data+xml") => "data",
                _ => null
            };
        }

        private byte[] ReadImportPart(string name) {
            byte[] bytes = _source.ReadPartBytesForSave(name);
            return _strictSource && MayProjectStrictXml(_source, name) ? ConvertStrictXml(bytes) ?? bytes : bytes;
        }

    }
}
