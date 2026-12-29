using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    /// Saving a presentation writes the loaded package again: every part is kept as it was, apart from pending edits,
    /// the normalizations a save applies (such as moving legacy slide visibility onto the slides), and the values a
    /// save refreshes in docProps/app.xml and docProps/core.xml.
    /// </summary>
    public sealed partial class PowerPointDocument {
        private const string NotesSlideContentType = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
        private const string NotesSlideRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesSlide";
        private const string VbaProjectRelationshipType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
        // Kept in their own type, so the document's static constructor doesn't carry them.
        private static class UnchangedSaveNames {
            internal static readonly HashSet<string> SlideSizeTypes = new(StringComparer.Ordinal) {
                "screen4x3", "letter", "A4", "35mm", "overhead", "banner", "custom", "ledger", "A3", "B4ISO", "B5ISO", "B4JIS", "B5JIS",
                "hagakiCard", "screen16x9", "screen16x10"
            };
        }

        /// <summary>
        /// Writes the package held by the owned engine with refreshed document properties. A subtype change or VBA
        /// removal applies to the saved copy, while the open document retains its source subtype and project.
        /// </summary>
        private bool TryCreateOwnedPackageBytes(bool keepsSubtype, string? destinationContentType, bool preserveVbaProject, out byte[] bytes,
            bool requireTransitionalTypes = false, long maxOutputBytes = long.MaxValue, OfficeLossPolicy lossPolicy = OfficeLossPolicy.Report) {
            bytes = Array.Empty<byte>();
            if (_packageStream is not { CanRead: true, CanSeek: true } packageStream) {
                return false;
            }

            if (_strictSource && GetPackage(edit: false) == null) return false;
            UnchangedSaveValues values;
            packageStream.Position = 0;
            // The package the load opened reads the bytes the document still holds; edits since are in the pending package.
            OfficeOpcPackage? loaded = _loadedPackage;
            OfficeOpcPackage package = loaded ?? OfficeOpcPackage.Open(packageStream, leaveOpen: true);
            try {
                if (!TryReadUnchangedSaveValues(package, _maximumSlideXmlCharacters, _pendingPackage,
                    _packageNotesAdded, out values)) return false;
            } finally {
                if (loaded == null) package.Dispose();
            }

            bool inferSubtype = destinationContentType == null;
            if (inferSubtype) {
                PowerPointPackageType inferred = preserveVbaProject && values.HasVbaProject
                    ? PowerPointPackageType.MacroEnabledPresentation : PowerPointPackageType.Presentation;
                keepsSubtype = _loadedDocumentType == inferred;
                destinationContentType = PresentationContentTypeForSave(inferred);
            }

            if (_authoredFooterDefinitions || values.HasFooterDefinitions) {
                PersistFooterDefinitions();
                RefreshFooterFields();
            }

            // Pending slide edits are saved with the properties, in one write.
            OfficeOpcEditablePackage? pending = _pendingPackage;
            packageStream.Position = 0;
            OfficeOpcEditablePackage editable = pending ?? OpenModelPackage(packageStream);
            bool kept = false;
            try {
                bool stripVba = values.HasVbaProject && !preserveVbaProject;
                if (stripVba) {
                    _saveReport.Add(new OfficeDiagnostic("powerpoint-vba-project-removed", OfficeDiagnosticSeverity.Warning,
                        "The presentation contains macros, and the selected file type cannot hold them.", null, "PowerPoint", OfficeConversionLossKind.Omission));
                    _saveReport.ThrowIfRefused(lossPolicy, "The presentation contains macros, and the selected file type cannot hold them. "
                        + "Save to .pptm, .potm or .ppsm, or set PowerPointSaveOptions.LossPolicy to Report to leave the macros out.");
                }
                bool projectOutput = !keepsSubtype || stripVba;
                bool validateSubtype = projectOutput || !IsLoadedStandardPresentation;
                List<string>? unreferenced = null;
                if (validateSubtype && !TryFindUnreferencedSubtypeParts(editable, keepsSubtype ? null : values.MainPart,
                    out unreferenced, requireTransitionalTypes, rejectMalformed: !requireTransitionalTypes)) return false;
                PackageSaveProjection? projection = null;
                if (projectOutput && !TryPlanPackageSaveProjection(editable, values.MainPart, keepsSubtype ? null : destinationContentType,
                    stripVba, out projection)) return false;
                if (!TryGetSavePropertyRoots(editable, values.CorePart, values.ApplicationPart,
                    _strictSource, out OfficeXmlNode core, out OfficeXmlNode application)) return false;
                if (_strictSource) NormalizeStrictRootRelationships(editable);

                if (values.HasLegacySlideVisibility) NormalizePackageSlideVisibility(editable, values.MainPart);
                OfficeOpenXmlChartWriter.RemoveRefusedBubbleElements(editable);

                EnsureApplicationProperty(application, "TotalTime", "0");
                EnsureApplicationProperty(application, "Application", "Microsoft Office PowerPoint");
                if (!_presentationFormatSet) SetApplicationProperty(application, "PresentationFormat", values.PresentationFormat);
                SetApplicationProperty(application, "Slides", values.Slides.ToString(CultureInfo.InvariantCulture));
                SetApplicationProperty(application, "Notes", values.Notes.ToString(CultureInfo.InvariantCulture));
                SetApplicationProperty(application, "HiddenSlides", values.HiddenSlides.ToString(CultureInfo.InvariantCulture));
                DateTime modified = DateTime.UtcNow;
                SetCoreProperty(core, OfficeXmlNamespaces.DublinCoreTerms, "modified", FormatPackageDate(modified));

                // The package is written into pooled chunks where the runtime has them, so the array the caller owns is
                // the only copy.
#if NET8_0_OR_GREATER
                using (var saved = new OfficeIMO.Core.Internal.OfficePooledWriteStream()) {
#else
                using (var saved = new MemoryStream(checked((int)Math.Min(int.MaxValue / 2, packageStream.Length + 4096)))) {
#endif
                    IReadOnlyDictionary<string, OfficeOpcEditablePackage.OutputPart>? parts =
                        projection == null ? null : CreatePackageSaveProjection(editable, projection);
                    if (validateSubtype && (inferSubtype || _useSubtypeCloneRelationships || unreferenced != null)) {
                        parts = ApplySubtypeCloneRelationships(editable, parts, values.MainPart,
                            keepsSubtype ? null : destinationContentType, unreferenced, retypeMainAfterClone: inferSubtype);
                    }
                    if (_strictSource) parts = CreateStrictSaveProjection(editable, parts, opaqueCopiedPartNames: _opaqueCopiedPartNames);
                    using (var limited = new OfficeLimitedWriteStream(saved, maxOutputBytes, leaveOpen: true, seekable: true)) editable.Save(limited, parts);
                    bytes = saved.ToArray();
                }
                // The document now holds what it saved: it keeps the package it
                // wrote, with the refreshed properties, and writes it out again only for whatever reads its bytes next.
                if (pending == null) {
                    _pendingPackage = editable;
                    _pendingSource = packageStream;
                }
                kept = true;
                _pendingEdits = true;
                // These presentations used rooted targets after their first save moved legacy visibility to the slides.
                _rootedAuthoringTargets |= values.HasLegacySlideVisibility;
                if (_accessMode == OfficeDocumentAccessMode.ReadWrite && (_properties != null || _applicationProperties != null)) {
                    RememberAssignedPackageDate("modified", modified);
                }
            } finally {
                if (!kept && pending == null) editable.Dispose();
            }
            return true;
        }

        private static bool TryGetSavePropertyRoots(OfficeOpcEditablePackage package, string? corePart, string? applicationPart,
            bool useGeneratedApplicationRelationshipId, out OfficeXmlNode core, out OfficeXmlNode application) {
            core = default;
            application = default;
            if (applicationPart != null) {
                OfficeXmlTree tree = package.GetXml(applicationPart);
                application = new OfficeXmlNode(tree, tree.Root);
                if (!application.Is(OfficeXmlNamespaces.ExtendedProperties, "Properties")) return false;
            }
            if (corePart != null) {
                OfficeXmlTree tree = package.GetXml(corePart, enforceCharacterLimit: false);
                core = new OfficeXmlNode(tree, tree.Root);
                if (!IsValidCoreProperties(core))
                    throw new System.Xml.XmlException("The presentation contains invalid core properties.");
            }

            if (application.IsNone) application = CreateApplicationPropertiesPart(package, useGeneratedApplicationRelationshipId);
            if (core.IsNone) core = CreateCorePropertiesPart(package);
            return true;
        }

        // System.IO.Packaging writes package dates in UTC with seven fractional digits.
        private static string FormatPackageDate(DateTime value) =>
            value.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fffffff'Z'", CultureInfo.InvariantCulture);

        private readonly struct UnchangedSaveValues {
            internal UnchangedSaveValues(string mainPart, string? applicationPart, string? corePart, int slides, int notes,
                int hiddenSlides, string presentationFormat, bool hasVbaProject, bool hasFooterDefinitions, bool hasLegacySlideVisibility) {
                MainPart = mainPart;
                ApplicationPart = applicationPart;
                CorePart = corePart;
                Slides = slides;
                Notes = notes;
                HiddenSlides = hiddenSlides;
                PresentationFormat = presentationFormat;
                HasVbaProject = hasVbaProject;
                HasFooterDefinitions = hasFooterDefinitions;
                HasLegacySlideVisibility = hasLegacySlideVisibility;
            }

            internal string MainPart { get; }
            internal string? ApplicationPart { get; }
            internal string? CorePart { get; }
            internal int Slides { get; }
            internal int Notes { get; }
            internal int HiddenSlides { get; }
            internal string PresentationFormat { get; }
            internal bool HasVbaProject { get; }
            internal bool HasFooterDefinitions { get; }
            internal bool HasLegacySlideVisibility { get; }
        }

        /// <summary>
        /// Reads the document properties a save would write. Finds legacy visibility flags on slide list entries
        /// so the save can move them onto the corresponding slides.
        /// </summary>
        private static bool TryReadUnchangedSaveValues(OfficeOpcPackage package, long maximumSlideXmlCharacters,
            OfficeOpcEditablePackage? parsed, bool notesAdded, out UnchangedSaveValues values) {
            values = default;
            string? main = package.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType);
            if (main == null) return false;
            string? application, core;
            bool validProperties = parsed != null
                ? TryReadPropertyPartNames(parsed, out application, out core)
                : TryReadPropertyPartNames(package, out application, out core);
            if (!validProperties) return false;
            if (!HasSavePropertyPart(package, parsed, application) || !HasSavePropertyPart(package, parsed, core)) return false;

            // Slides removed or moved since the load changed the slide list in the pending package, which is read instead.
            OfficeXmlTree? presentationTree = parsed?.GetParsedXml(main);
            // A presentation part replaced as bytes is read from the replacement, which the save writes.
            if (presentationTree == null && parsed?.GetPartContentState(main, out _) is byte[]) {
                byte[] replaced = parsed.ReadPartBytesForSave(main);
                presentationTree = OfficeXmlTree.Parse(replaced, replaced.Length, parsed.Namespaces);
            }
            var slideIds = new List<string>();
            HashSet<string>? legacyHiddenIds = null;
            bool hasLegacySlideVisibility = false;
            int hidden = 0;
            string presentationFormat = "Widescreen";
            bool hasFooterDefinitions = false;
            if (presentationTree != null) {
                if (!TryReadPresentation(presentationTree, slideIds, ref presentationFormat, out hasFooterDefinitions,
                    ref legacyHiddenIds, ref hasLegacySlideVisibility, ref hidden)) return false;
            } else {
                OfficeXmlPullReader reader = package.OpenXml(main, out OfficePooledBytes content, processMarkupCompatibility: false);
                using (content) {
                    // Slides are the entries of the first slide list under the root; footer
                    // definitions are extensions in the root's extension list.
                    bool inSlideList = false, slideListSeen = false, inExtensionList = false;
                    while (reader.Read()) {
                        if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                        if (reader.Depth == 2) {
                            inSlideList = !slideListSeen && reader.IsElement(OfficeXmlNamespaces.PresentationML, "sldIdLst");
                            slideListSeen |= inSlideList;
                            inExtensionList = reader.IsElement(OfficeXmlNamespaces.PresentationML, "extLst");
                        }
                        if (reader.Depth == 3 && inSlideList && reader.IsElement(OfficeXmlNamespaces.PresentationML, "sldId")) {
                            reader.TryGetAttribute(OfficeXmlNamespaces.Relationships, "id", out string id);
                            if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "show", out string legacyShow)) {
                                RecordLegacySlideVisibility(id, legacyShow, ref legacyHiddenIds, ref hasLegacySlideVisibility, ref hidden);
                            }
                            slideIds.Add(id);
                        } else if (reader.Depth == 2 && reader.IsElement(OfficeXmlNamespaces.PresentationML, "sldSz")) {
                            string? sizeType = reader.TryGetAttribute(OfficeXmlNamespaces.None, "type", out string type) ? type : null;
                            if (sizeType != null && !UnchangedSaveNames.SlideSizeTypes.Contains(sizeType)) return false;
                            reader.TryGetAttribute(OfficeXmlNamespaces.None, "cx", out string cx);
                            reader.TryGetAttribute(OfficeXmlNamespaces.None, "cy", out string cy);
                            presentationFormat = DescribeSlideSize(sizeType, cx, cy);
                        } else if (reader.Depth == 3 && inExtensionList && reader.IsElement(OfficeXmlNamespaces.PresentationML, "ext")
                            && reader.TryGetAttribute(OfficeXmlNamespaces.None, "uri", out string uri)
                            && string.Equals(uri, FooterDefinitionsUri, StringComparison.Ordinal)) {
                            hasFooterDefinitions = true;
                        }
                    }
                }
            }

            // The presentation's relationships from the pending package, by id, read once rather than per slide.
            Dictionary<string, string?>? pendingTargets = null;
            if (presentationTree != null) {
                pendingTargets = new Dictionary<string, string?>(StringComparer.Ordinal);
                foreach ((string id, string type, string? target, bool external) in MainRelationshipsById(parsed!, main)) {
                    if (!pendingTargets.ContainsKey(id)) pendingTargets.Add(id, external ? null : target);
                }
            }
            foreach (string id in slideIds) {
                if (id.Length == 0) continue;
                string? slide;
                if (pendingTargets != null) {
                    slide = pendingTargets.TryGetValue(id, out string? target) ? target : null;
                    if (slide == null || !parsed!.PartExists(slide)) return false;
                } else {
                    OfficeOpcRelationship? relationship = package.FindRelationship(main, id);
                    slide = relationship?.TargetPartName;
                    if (slide == null || relationship!.IsExternal || !package.PartExists(slide)) return false;
                }
                // A slide a replacement already parsed is read from its tree; text edits leave its visibility as it was.
                bool? show;
                // A slide added since the load, parsed or not, is only in the pending package, even where it took the
                // name of a slide removed before it.
                if ((parsed?.GetParsedXml(slide) ?? (parsed != null && !parsed.IsStoredPart(slide) ? parsed.GetXml(slide) : null)) is { } tree) {
                    if (parsed!.IsStoredPart(slide) && package.GetPartLength(slide) > SlidePartLimit(maximumSlideXmlCharacters)) {
                        using Stream input = parsed.OpenPartContentStream(slide, default);
                        show = PowerPointXmlReader.ReadSlideShow(input, maximumSlideXmlCharacters);
                    } else {
                        string? value = tree.GetAttribute(tree.Root, OfficeXmlNamespaces.None, "show");
                        if (!TryParseShow(value, out show)) show = System.Xml.XmlConvert.ToBoolean(value!);
                    }
                } else {
                    show = ReadUnchangedSlideShow(package, slide, maximumSlideXmlCharacters);
                }
                if (show == false || show == null && legacyHiddenIds?.Contains(id) == true) hidden++;
            }

            // Notes count slide parts, each once. A package with notes slides declares their content type, so without one
            // declared no slide's relationships need reading.
            var slideParts = new HashSet<string>(OfficeAsciiIgnoreCaseComparer.Instance);
            bool notesDeclared = notesAdded || package.DeclaresContentType(NotesSlideContentType);
            int notes = 0;
            bool hasVbaProject = false;
            bool pendingRelationships = parsed?.GetParsedXml(OfficeOpcPartNames.GetRelationshipsPartName(main)) != null;
            foreach ((string type, string? target, bool external) in MainRelationships(package, parsed, pendingRelationships, main)) {
                if (!external && string.Equals(type, VbaProjectRelationshipType, StringComparison.Ordinal)) {
                    if (target == null || !(parsed?.PartExists(target) ?? package.PartExists(target)) ||
                        (parsed?.GetContentType(target) ?? package.GetContentType(target)) != VbaProjectContentType) return false;
                    hasVbaProject = true;
                }
                if (external || !string.Equals(type, OfficeOpcPackage.SlideRelationshipType, StringComparison.Ordinal)
                    || target is not { } slide || !slideParts.Add(OfficeOpcPackage.GetPartIdentity(slide))) {
                    continue;
                }
                // A slide still listed keeps its relationships as loaded; a removed slide's notes left with it.
                if (!notesDeclared) continue;
                // A slide whose relationships changed since the load, or that was added since, is read from the
                // pending package; the others keep their relationships as loaded.
                string slideRelationships = OfficeOpcPartNames.GetRelationshipsPartName(slide);
                string? notesPart = parsed != null && (!package.PartExists(slide) || parsed.GetParsedXml(slideRelationships) != null)
                    ? FirstRelatedPart(parsed, slide, NotesSlideRelationshipType)
                    : package.GetRelatedPartName(slide, NotesSlideRelationshipType);
                if (notesPart != null && (parsed?.PartExists(notesPart) ?? package.PartExists(notesPart))) notes++;
            }

            values = new UnchangedSaveValues(main, application, core, slideIds.Count, notes, hidden, presentationFormat,
                hasVbaProject, hasFooterDefinitions, hasLegacySlideVisibility);
            return true;
        }

        private static bool HasSavePropertyPart(OfficeOpcPackage source, OfficeOpcEditablePackage? pending, string? part) =>
            part == null || (pending?.PartExists(part) ?? source.PartExists(part));

        private static string? FirstRelatedPart(OfficeOpcEditablePackage package, string? source, string type) {
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(source);
            if (!package.PartExists(relationshipsPart)) return null;
            OfficeXmlTree relationships = package.GetXml(relationshipsPart);
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                if (OfficeXmlNamespaces.NormalizeRelationshipType(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty) != type) continue;
                return OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target"));
            }
            return null;
        }

        // Only the on-screen 4:3, 16:9 and 16:10 presets are standard or widescreen. A slide size with no type is
        // custom, as the schema defaults it, except PowerPoint's own 13.333 by 7.5 inch widescreen, which it writes
        // with no type because the schema has no preset for it.
        private static string DescribeSlideSize(string? sizeType, string? cx, string? cy) {
            if (sizeType == "screen4x3") return "Standard";
            if (sizeType == "screen16x9" || sizeType == "screen16x10") return "Widescreen";
            if (sizeType == null && IsLength(cx, 12192000) && IsLength(cy, 6858000)) return "Widescreen";
            return "Custom";

            // XML Schema integers allow a sign, leading zeros and surrounding spaces.
            static bool IsLength(string? value, long expected) =>
                long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long length) && length == expected;
        }

        // The pending package's presentation, read as the pull reader reads the loaded one.
        private static bool TryReadPresentation(OfficeXmlTree presentation, List<string> slideIds, ref string presentationFormat,
            out bool hasFooterDefinitions, ref HashSet<string>? legacyHiddenIds, ref bool hasLegacySlideVisibility, ref int hidden) {
            hasFooterDefinitions = false;
            int root = presentation.Root;
            if (!presentation.IsElement(root, OfficeXmlNamespaces.PresentationML, "presentation")) return false;
            int list = presentation.FindChild(root, OfficeXmlNamespaces.PresentationML, "sldIdLst");
            if (list != OfficeXmlTree.NoNode) {
                for (int entry = presentation.FindChild(list, OfficeXmlNamespaces.PresentationML, "sldId"); entry != OfficeXmlTree.NoNode;
                     entry = presentation.FindNextSibling(entry, OfficeXmlNamespaces.PresentationML, "sldId")) {
                    presentation.TryGetAttribute(entry, OfficeXmlNamespaces.Relationships, "id", out string id);
                    if (presentation.TryGetAttribute(entry, OfficeXmlNamespaces.None, "show", out string legacyShow)) {
                        RecordLegacySlideVisibility(id, legacyShow, ref legacyHiddenIds, ref hasLegacySlideVisibility, ref hidden);
                    }
                    slideIds.Add(id);
                }
            }
            for (int child = presentation.FirstChildOf(root); child != OfficeXmlTree.NoNode; child = presentation.NextSiblingOf(child)) {
                if (presentation.IsElement(child, OfficeXmlNamespaces.PresentationML, "sldSz")) {
                    string? sizeType = presentation.TryGetAttribute(child, OfficeXmlNamespaces.None, "type", out string type) ? type : null;
                    if (sizeType != null && !UnchangedSaveNames.SlideSizeTypes.Contains(sizeType)) return false;
                    presentation.TryGetAttribute(child, OfficeXmlNamespaces.None, "cx", out string cx);
                    presentation.TryGetAttribute(child, OfficeXmlNamespaces.None, "cy", out string cy);
                    presentationFormat = DescribeSlideSize(sizeType, cx, cy);
                } else if (presentation.IsElement(child, OfficeXmlNamespaces.PresentationML, "extLst")) {
                    for (int extension = presentation.FindChild(child, OfficeXmlNamespaces.PresentationML, "ext"); extension != OfficeXmlTree.NoNode;
                         extension = presentation.FindNextSibling(extension, OfficeXmlNamespaces.PresentationML, "ext")) {
                        if (string.Equals(presentation.GetAttribute(extension, OfficeXmlNamespaces.None, "uri"), FooterDefinitionsUri, StringComparison.Ordinal))
                            hasFooterDefinitions = true;
                    }
                }
            }
            return true;
        }

        private static void RecordLegacySlideVisibility(string id, string legacyShow, ref HashSet<string>? hiddenIds,
            ref bool hasLegacySlideVisibility, ref int hiddenWithoutSlide) {
            bool hidden = PowerPointSlide.IsHiddenShowValue(legacyShow);
            if (id.Length == 0) {
                if (hidden) hiddenWithoutSlide++;
                return;
            }
            hasLegacySlideVisibility = true;
            if (hidden) {
                (hiddenIds ??= new HashSet<string>(StringComparer.Ordinal)).Add(id);
            }
        }

        private static void NormalizePackageSlideVisibility(OfficeOpcEditablePackage package, string main) {
            OfficeXmlTree tree = package.GetXml(main);
            int list = tree.FindChild(tree.Root, OfficeXmlNamespaces.PresentationML, "sldIdLst");
            if (list == OfficeXmlTree.NoNode) return;
            var targets = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach ((string id, _, string? target, bool external) in MainRelationshipsById(package, main)) {
                if (!external && target != null && !targets.ContainsKey(id)) targets.Add(id, target);
            }
            for (int entry = tree.FindChild(list, OfficeXmlNamespaces.PresentationML, "sldId"); entry != OfficeXmlTree.NoNode;
                 entry = tree.FindNextSibling(entry, OfficeXmlNamespaces.PresentationML, "sldId")) {
                if (!tree.TryGetAttribute(entry, OfficeXmlNamespaces.None, "show", out string legacyShow)) continue;
                if (!tree.TryGetAttribute(entry, OfficeXmlNamespaces.Relationships, "id", out string id) || id.Length == 0) continue;
                if (PowerPointSlide.IsHiddenShowValue(legacyShow) &&
                    targets.TryGetValue(id, out string? target)) {
                    OfficeXmlTree slide = package.GetXml(target);
                    if (slide.GetAttribute(slide.Root, OfficeXmlNamespaces.None, "show") == null) {
                        new OfficeXmlNode(slide, slide.Root).SetBooleanAttribute("show", false);
                    }
                }
                tree.RemoveAttribute(entry, OfficeXmlNamespaces.None, "show");
            }
        }

        // The pending package's relationships of the presentation part, with their ids.
        private static IEnumerable<(string Id, string Type, string? Target, bool External)> MainRelationshipsById(OfficeOpcEditablePackage parsed, string main) {
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(main);
            if (!parsed.PartExists(relationshipsPart)) yield break;
            OfficeXmlTree relationships = parsed.GetXml(relationshipsPart);
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                string? id = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
                if (id == null) continue;
                bool external = string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                yield return (id, string.Empty, external ? null : OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target")), external);
            }
        }

        // The presentation part's relationships may change independently of the slide list.
        private static IEnumerable<(string Type, string? Target, bool External)> MainRelationships(OfficeOpcPackage package,
            OfficeOpcEditablePackage? parsed, bool pending, string main) {
            if (!pending) {
                foreach (OfficeOpcRelationship relationship in package.GetRelationships(main)) {
                    yield return (relationship.Type, relationship.TargetPartName, relationship.IsExternal);
                }
                yield break;
            }
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(main);
            if (!parsed!.PartExists(relationshipsPart)) yield break;
            OfficeXmlTree relationships = parsed.GetXml(relationshipsPart);
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                string type = OfficeXmlNamespaces.NormalizeRelationshipType(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty);
                bool external = string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                yield return (type, external ? null : OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target")), external);
            }
        }

        // Small UTF-8 slide parts can be inspected at their first element. For larger or unusual markup,
        // the streaming XML reader enforces the limit in characters and reports invalid XML consistently.
        private static long SlidePartLimit(long maximumSlideXmlCharacters) => maximumSlideXmlCharacters > 0
            ? Math.Min(PowerPointXmlReader.MaximumPackageXmlCharacters, maximumSlideXmlCharacters)
            : PowerPointXmlReader.MaximumPackageXmlCharacters;

        private static bool? ReadUnchangedSlideShow(OfficeOpcPackage package, string slide, long maximumSlideXmlCharacters) {
            if (package.GetPartLength(slide) <= SlidePartLimit(maximumSlideXmlCharacters)) {
                try {
                    OfficeXmlPullReader reader = package.OpenXml(slide, out OfficePooledBytes content, processMarkupCompatibility: false);
                    using (content) {
                        while (reader.Read()) {
                            if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                            if (TryParseShow(reader.TryGetAttribute(OfficeXmlNamespaces.None, "show", out string value) ? value : null,
                                out bool? show)) return show;
                            break;
                        }
                    }
                } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                    // The streaming reader accepts other XML encodings and reports malformed documents.
                }
            }
            using Stream input = package.OpenPartContentStream(slide, default);
            return PowerPointXmlReader.ReadSlideShow(input, maximumSlideXmlCharacters);
        }

        // An absent attribute is distinct from an explicit boolean value.
        private static bool TryParseShow(string? value, out bool? show) {
            show = null;
            if (value == null) return true;
            switch (value.Trim(' ', '\t', '\r', '\n')) {
                case "true": case "1": show = true; return true;
                case "false": case "0": show = false; return true;
                default: return false;
            }
        }
    }
}
