using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>Tracks element wrappers whose owning slide can be removed.</summary>
    internal interface IPackageElementLifetime {
        void InvalidateRemoved();
    }

    public sealed partial class PowerPointDocument {
        // Slides by part identity, and the slide list in order, read again after the list changes.
        private Dictionary<string, PowerPointSlide>? _packageSlides;
        private List<PowerPointSlide>? _packageSlideOrder;

        /// <summary>
        /// The package that holds what is read and edited, opened on first use; null when the document
        /// can't be read that way. <paramref name="edit"/> also requires that it can be edited.
        /// </summary>
        private OfficeOpcEditablePackage? GetPackage(bool edit) {
            if (_disposed || edit && _accessMode != OfficeDocumentAccessMode.ReadWrite
                || _packageStream is not { CanRead: true, CanSeek: true } stream) {
                return null;
            }
            if (_pendingPackage == null) {
                stream.Position = 0;
                _pendingPackage = OpenModelPackage(stream);
                _validatedSlideParts = null;
                _pendingSource = stream;
                if (ProcessesMarkupCompatibility) ConfigurePackageMarkupCompatibility(_pendingPackage);
            }
            return _pendingPackage;
        }

        private OfficeOpcEditablePackage OpenModelPackage(Stream source) {
            OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(source, leaveOpen: true,
                maximumPartXmlCharacters: _deferredPackageOptions?.MaxCharactersInPart ?? 0);
            try {
                if (_loadedPackage?.HasInterleavedParts == true) {
                    package.AssembleInterleavedParts(default);
                }
                return package;
            } catch {
                package.Dispose();
                throw;
            }
        }

        // Whether notes were added since the load, so a save counts notes the loaded package had no content type for.
        private bool _packageNotesAdded;

        // Live wrappers whose backing content may need invalidation when a slide is removed.
        private List<WeakReference<IPackageElementLifetime>>? _packageBindings;

        internal void RegisterPackageElement(IPackageElementLifetime binding) {
            List<WeakReference<IPackageElementLifetime>> bindings = _packageBindings ??= new List<WeakReference<IPackageElementLifetime>>();
            // Wrappers read and dropped leave dead entries; they are cleared whenever the list doubles, so it tracks the
            // wrappers still alive rather than every read.
            if (bindings.Count >= Math.Max(64, _packageBindingsPruneAt)) {
                bindings.RemoveAll(reference => !reference.TryGetTarget(out _));
                _packageBindingsPruneAt = Math.Max(64, bindings.Count * 2);
            }
            bindings.Add(new WeakReference<IPackageElementLifetime>(binding));
        }

        private int _packageBindingsPruneAt;

        // Makes every object still alive whose content was removed unusable; called before the package that held it goes.
        private void InvalidateRemovedPackageObjects() {
            if (_packageBindings == null) return;
            foreach (WeakReference<IPackageElementLifetime> reference in _packageBindings) {
                if (reference.TryGetTarget(out IPackageElementLifetime? binding)) binding.InvalidateRemoved();
            }
        }

        /// <summary>Whether slides and shapes can be edited in the package.</summary>
        internal bool CanEditPackage => GetPackage(edit: true) != null;

        /// <summary>The package the document is read from, or null when it can't be read that way.</summary>
        internal OfficeOpcEditablePackage? ReadablePackage => GetPackage(edit: false);

        /// <summary>The package edited in place, or null when the document can't be edited that way.</summary>
        internal OfficeOpcEditablePackage? EditablePackage => GetPackage(edit: true);

        /// <summary>Records an edit made in the package, so the next save writes it.</summary>
        internal void MarkPackageEdited() => _pendingEdits = true;

        /// <summary>A part's tree in the package, or null when the package can't be read that way.</summary>
        internal OfficeXmlTree? GetPackageXml(string partName, bool enforceCharacterLimit = true) {
            if (GetPackage(edit: false) is not { } package || !package.PartExists(partName)) return null;
            try {
                return package.GetXml(partName, enforceCharacterLimit);
            } catch (System.Xml.XmlException) when (!enforceCharacterLimit || _deferredPackageOptions?.MaxCharactersInPart is not > 0 ||
                !package.TryGetStoredLength(partName, out long length) || length <= _deferredPackageOptions.MaxCharactersInPart) {
                return null;
            } catch (InvalidDataException) {
                return null;
            }
        }

        /// <summary>
        /// A slide's notes tree when the model would read the notes without adding anything: the notes slide links back to
        /// the slide and to the presentation's notes master, which has a theme and is listed in the presentation. Null
        /// otherwise, and the model reads or creates them.
        /// </summary>
        internal OfficeXmlTree? GetPackageNotes(string slidePart) {
            if (GetPackage(edit: false) is not { } package) return null;
            try {
                string? notes = FirstRelated(package, slidePart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesSlide", out _);
                PackageSlideList? slides = notes == null ? null : PackageSlideList.ReadPresentation(package);
                if (notes == null || slides == null) return null;
                string? master = FirstRelated(package, slides.Main, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesMaster", out string? masterRelationship);
                if (master == null || masterRelationship == null
                    || FirstRelated(package, master, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "theme", out _) == null
                    || !Relates(package, notes, slidePart) || !Relates(package, notes, master)) {
                    return null;
                }
                OfficeXmlTree presentation = slides.Presentation;
                int list = presentation.FindChild(presentation.Root, OfficeXmlNamespaces.PresentationML, "notesMasterIdLst");
                bool listed = false;
                for (int entry = list == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : presentation.FindChild(list, OfficeXmlNamespaces.PresentationML, "notesMasterId");
                     entry != OfficeXmlTree.NoNode && !listed; entry = presentation.FindNextSibling(entry, OfficeXmlNamespaces.PresentationML, "notesMasterId")) {
                    listed = presentation.GetAttribute(entry, OfficeXmlNamespaces.Relationships, "id") == masterRelationship;
                }
                if (!listed || !package.GetXml(master).IsElement(package.GetXml(master).Root, OfficeXmlNamespaces.PresentationML, "notesMaster")) return null;
                OfficeXmlTree tree = package.GetXml(notes);
                return tree.IsElement(tree.Root, OfficeXmlNamespaces.PresentationML, "notes") ? tree : null;
            } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                return null;
            }
        }

        /// <summary>
        /// Adds a notes slide to a slide that has none, as the notes model creates it on first use: an empty body
        /// placeholder, a relationship back to the slide and one to the presentation's notes master, which is added first
        /// when the presentation has none. Null, having changed nothing, when the slide has notes or the presentation has a
        /// notes master the model would repair.
        /// </summary>
        internal OfficeXmlTree? TryCreatePackageNotes(string slidePart, bool rootedTargets = false) {
            rootedTargets |= _rootedAuthoringTargets;
            if (GetPackage(edit: true) is not { } package) return null;
            try {
                // A notes relationship to a part that holds no notes is replaced, as nothing reads it as notes; any other
                // notes relationship, even one whose part is missing, is the model's to handle. They are removed only once
                // the notes can be added.
                List<int>? misdirected = null;
                if (HasRelationshipOfType(package, slidePart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesSlide")
                    && (misdirected = NonNotesRelationships(package, slidePart)) == null) {
                    return null;
                }
                // Notes go in a folder beside the slide's folder, which a slide at the package root doesn't have.
                string slideDirectory = slidePart.Substring(0, slidePart.LastIndexOf('/'));
                if (slideDirectory.LastIndexOf('/') < 0) return null;
                if (PackageSlideList.ReadPresentation(package) is not { } slides) return null;
                string? master = FirstRelated(package, slides.Main, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesMaster", out string? masterRelationship);
                // A presentation without a notes master gets the default one, as the model adds it on first use.
                bool addMaster = master == null && !HasRelationshipOfType(package, slides.Main, NotesMasterRelationshipType);
                bool repairTheme = master != null && FirstRelated(package, master, PowerPointPartRef.ThemeRelationshipType, out _) == null;
                using OfficeOpcEditablePackage.Edit? edit = addMaster || repairTheme ? package.BeginEdit() : null;
                if (addMaster) {
                    package.GetXml(slides.Main);
                    if (!TryAddPackageNotesMaster(package, slides, out master, out masterRelationship, out bool addedPresentationTheme)) return null;
                    rootedTargets |= addedPresentationTheme;
                } else if (repairTheme) {
                    if (HasRelationshipOfType(package, master!, PowerPointPartRef.ThemeRelationshipType)) return null;
                    byte[]? theme = ReadNotesMasterTheme(package, slides.Main, out bool addPresentationTheme);
                    if (theme == null) return null;
                    AddNotesMasterTheme(package, master!, theme, rootedTargets: true,
                        defaultThemeOwner: addPresentationTheme ? slides.Main : null);
                    rootedTargets = true;
                }
                if (master == null || masterRelationship == null) return null;
                OfficeXmlTree masterTree = package.GetXml(master);
                if (!masterTree.IsElement(masterTree.Root, OfficeXmlNamespaces.PresentationML, "notesMaster")) return null;
                OfficeXmlTree presentation = slides.Presentation;
                int list = presentation.FindChild(presentation.Root, OfficeXmlNamespaces.PresentationML, "notesMasterIdLst");
                bool listed = false;
                for (int entry = list == OfficeXmlTree.NoNode ? OfficeXmlTree.NoNode : presentation.FindChild(list, OfficeXmlNamespaces.PresentationML, "notesMasterId");
                     entry != OfficeXmlTree.NoNode && !listed; entry = presentation.FindNextSibling(entry, OfficeXmlNamespaces.PresentationML, "notesMasterId")) {
                    listed = presentation.GetAttribute(entry, OfficeXmlNamespaces.Relationships, "id") == masterRelationship;
                }
                if (!listed) return null;
                if (misdirected != null) {
                    OfficeXmlTree slideRelationshipTree = package.GetXml(OfficeOpcPartNames.GetRelationshipsPartName(slidePart));
                    foreach (int node in misdirected) slideRelationshipTree.Remove(node);
                }

                // The slide's first free rIdN, as the notes model picks it.
                var used = new HashSet<string>(StringComparer.Ordinal);
                string slideRelationships = OfficeOpcPartNames.GetRelationshipsPartName(slidePart);
                if (package.PartExists(slideRelationships)) {
                    OfficeXmlTree relationships = package.GetXml(slideRelationships);
                    for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                         node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                        if (relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id") is { } existing) used.Add(existing);
                    }
                }
                int number = 1;
                string notesRelationship;
                do {
                    notesRelationship = "rId" + number.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    number++;
                } while (used.Contains(notesRelationship));

                const string notesContentType = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
                string slideFolder = slidePart.Substring(0, slidePart.LastIndexOf('/'));
                string notesPart = NextPartName(package, notesContentType, slideFolder.Substring(0, slideFolder.LastIndexOf('/') + 1) + "notesSlides/notesSlide", ".xml");
                OfficeXmlTree notes = package.CreateXmlPart(notesPart, notesContentType, OfficeXmlNamespaces.PresentationML, "notes", 32);
                WriteBlankNotes(notes);
                package.AddRelationship(slidePart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesSlide",
                    rootedTargets ? notesPart : OfficeOpcPartNames.GetRelativeTarget(slidePart, notesPart), id: notesRelationship);
                package.AddRelationship(notesPart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "slide",
                    rootedTargets ? slidePart : OfficeOpcPartNames.GetRelativeTarget(notesPart, slidePart), id: OfficeOpcEditablePackage.RandomRelationshipId());
                package.AddRelationship(notesPart, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesMaster",
                    rootedTargets ? master : OfficeOpcPartNames.GetRelativeTarget(notesPart, master), id: OfficeOpcEditablePackage.RandomRelationshipId());
                edit?.Commit();
                _pendingRelationships = null;
                _pendingEdits = true;
                _packageNotesAdded = true;
                return notes;
            } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                return null;
            }
        }

        // The slide's notes relationships when every one targets an existing part whose root is not p:notes; null when one
        // targets notes or a missing part.
        private static List<int>? NonNotesRelationships(OfficeOpcEditablePackage package, string slidePart) {
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(slidePart);
            OfficeXmlTree relationships = package.GetXml(relationshipsPart);
            var removed = new List<int>();
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (OfficeXmlNamespaces.NormalizeRelationshipType(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty)
                    != OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "notesSlide") continue;
                if (string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) return null;
                string? target = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target"));
                if (target == null || !package.PartExists(target)) return null;
                OfficeXmlTree content = package.GetXml(target);
                if (content.IsElement(content.Root, OfficeXmlNamespaces.PresentationML, "notes")) return null;
                removed.Add(node);
            }
            return removed;
        }

        // The notes slide the notes model writes: a group named for the notes, and the body placeholder with one empty run.
        private static void WriteBlankNotes(OfficeXmlTree notes) {
            int root = notes.Root;
            notes.DeclareNamespace(root, "a", "http://schemas.openxmlformats.org/drawingml/2006/main");
            notes.DeclareNamespace(root, "p", "http://schemas.openxmlformats.org/presentationml/2006/main");
            int tree = Append(notes, Append(notes, root, OfficeXmlNamespaces.PresentationML, "cSld"), OfficeXmlNamespaces.PresentationML, "spTree");
            int group = Append(notes, tree, OfficeXmlNamespaces.PresentationML, "nvGrpSpPr");
            int groupDrawing = Append(notes, group, OfficeXmlNamespaces.PresentationML, "cNvPr");
            notes.SetAttribute(groupDrawing, OfficeXmlNamespaces.None, "id", "1");
            notes.SetAttribute(groupDrawing, OfficeXmlNamespaces.None, "name", "Notes Group Shape");
            Append(notes, group, OfficeXmlNamespaces.PresentationML, "cNvGrpSpPr");
            Append(notes, group, OfficeXmlNamespaces.PresentationML, "nvPr");
            int transform = Append(notes, Append(notes, tree, OfficeXmlNamespaces.PresentationML, "grpSpPr"), OfficeXmlNamespaces.DrawingML, "xfrm");
            AppendPoint(notes, transform, "off", "x", "y");
            AppendPoint(notes, transform, "ext", "cx", "cy");
            AppendPoint(notes, transform, "chOff", "x", "y");
            AppendPoint(notes, transform, "chExt", "cx", "cy");
            int shape = Append(notes, tree, OfficeXmlNamespaces.PresentationML, "sp");
            int nonVisual = Append(notes, shape, OfficeXmlNamespaces.PresentationML, "nvSpPr");
            int drawing = Append(notes, nonVisual, OfficeXmlNamespaces.PresentationML, "cNvPr");
            notes.SetAttribute(drawing, OfficeXmlNamespaces.None, "id", "2");
            notes.SetAttribute(drawing, OfficeXmlNamespaces.None, "name", "Notes Placeholder 1");
            notes.SetAttribute(Append(notes, Append(notes, nonVisual, OfficeXmlNamespaces.PresentationML, "cNvSpPr"), OfficeXmlNamespaces.DrawingML, "spLocks"),
                OfficeXmlNamespaces.None, "noGrp", "1");
            int placeholder = Append(notes, Append(notes, nonVisual, OfficeXmlNamespaces.PresentationML, "nvPr"), OfficeXmlNamespaces.PresentationML, "ph");
            notes.SetAttribute(placeholder, OfficeXmlNamespaces.None, "type", "body");
            notes.SetAttribute(placeholder, OfficeXmlNamespaces.None, "idx", "1");
            Append(notes, shape, OfficeXmlNamespaces.PresentationML, "spPr");
            int body = Append(notes, shape, OfficeXmlNamespaces.PresentationML, "txBody");
            Append(notes, body, OfficeXmlNamespaces.DrawingML, "bodyPr");
            Append(notes, body, OfficeXmlNamespaces.DrawingML, "lstStyle");
            int paragraph = Append(notes, body, OfficeXmlNamespaces.DrawingML, "p");
            int run = Append(notes, paragraph, OfficeXmlNamespaces.DrawingML, "r");
            notes.SetAttribute(Append(notes, run, OfficeXmlNamespaces.DrawingML, "rPr"), OfficeXmlNamespaces.None, "lang", "en-US");
            Append(notes, run, OfficeXmlNamespaces.DrawingML, "t");
            notes.SetAttribute(Append(notes, paragraph, OfficeXmlNamespaces.DrawingML, "endParaRPr"), OfficeXmlNamespaces.None, "lang", "en-US");
            Append(notes, Append(notes, root, OfficeXmlNamespaces.PresentationML, "clrMapOvr"), OfficeXmlNamespaces.DrawingML, "masterClrMapping");
        }

        // The first internal relationship of a type.
        private static string? FirstRelated(OfficeOpcEditablePackage package, string? source, string type, out string? id) {
            id = null;
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(source);
            if (!package.PartExists(relationshipsPart)) return null;
            OfficeXmlTree relationships = package.GetXml(relationshipsPart);
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                if (OfficeXmlNamespaces.NormalizeRelationshipType(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty) != type) continue;
                string? target = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target"));
                if (target == null || !package.PartExists(target)) return null;
                id = relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id");
                return target;
            }
            return null;
        }

        private static bool HasRelationshipOfType(OfficeOpcEditablePackage package, string source, string type) {
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(source);
            if (!package.PartExists(relationshipsPart)) return false;
            OfficeXmlTree relationships = package.GetXml(relationshipsPart);
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (OfficeXmlNamespaces.NormalizeRelationshipType(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Type") ?? string.Empty) == type) return true;
            }
            return false;
        }

        // Whether a part has an internal relationship to another part.
        private static bool Relates(OfficeOpcEditablePackage package, string source, string target) {
            string relationshipsPart = OfficeOpcPartNames.GetRelationshipsPartName(source);
            if (!package.PartExists(relationshipsPart)) return false;
            OfficeXmlTree relationships = package.GetXml(relationshipsPart);
            for (int node = relationships.FindChild(relationships.Root, OfficeXmlNamespaces.PackageRelationships, "Relationship"); node != OfficeXmlTree.NoNode;
                 node = relationships.FindNextSibling(node, OfficeXmlNamespaces.PackageRelationships, "Relationship")) {
                if (string.Equals(relationships.GetAttribute(node, OfficeXmlNamespaces.None, "TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                string? resolved = OfficeOpcPartNames.ResolveRelationshipTarget(relationshipsPart, relationships.GetAttribute(node, OfficeXmlNamespaces.None, "Target"));
                if (resolved != null && OfficeAsciiIgnoreCaseComparer.Instance.Equals(PartIdentity(resolved), PartIdentity(target))) return true;
            }
            return false;
        }

        /// <summary>A slide's entry in the presentation's slide list in the package, or null when it can't be read there.</summary>
        internal (OfficeXmlTree Tree, int Node)? GetPackageSlideEntry(string slidePart) {
            if (GetPackage(edit: false) is not { } package) return null;
            try {
                if (_packageSlideEntries == null) {
                    if (ReadSlideList(package) is not { } slides) return null;
                    _packageSlideEntries = slides;
                    _packageSlideEntryIndex = new Dictionary<string, int>(OfficeAsciiIgnoreCaseComparer.Instance);
                    for (int index = 0; index < slides.Entries.Count; index++) _packageSlideEntryIndex[PartIdentity(slides.Entries[index].Part)] = index;
                }
                return _packageSlideEntryIndex!.TryGetValue(PartIdentity(slidePart), out int found)
                    ? (_packageSlideEntries.Presentation, _packageSlideEntries.Entries[found].Node) : null;
            } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                return null;
            }
        }

        internal bool IsOverPartLimit(OfficeOpcEditablePackage package, string partName) =>
            package.TryGetStoredLength(partName, out long length) && length > _maximumSlideXmlCharacters;

        /// <summary>The slide list and each slide's entry index by part identity, rebuilt after the slide list changes.</summary>
        private PackageSlideList? _packageSlideEntries;
        private Dictionary<string, int>? _packageSlideEntryIndex;

        /// <summary>The slides in order, read from the package, or null when the slide list cannot be read.</summary>
        internal List<PowerPointSlide>? GetPackageSlides() {
            if (_packageSlideOrder != null) return _packageSlideOrder;
            if (!_disposed && _pendingPackage == null && _validatedSlideParts is { } loadedParts) {
                var byPart = new Dictionary<string, PowerPointSlide>(loadedParts.Count, OfficeAsciiIgnoreCaseComparer.Instance);
                var loadedOrder = new List<PowerPointSlide>(loadedParts.Count);
                foreach (string part in loadedParts) {
                    string identity = PartIdentity(part);
                    if (byPart.ContainsKey(identity)) return null;
                    var slide = new PowerPointSlide(this, part);
                    byPart.Add(identity, slide);
                    loadedOrder.Add(slide);
                }
                _validatedSlideParts = null;
                _packageSlides = byPart;
                return _packageSlideOrder = loadedOrder;
            }
            if (GetPackage(edit: false) is not { } package) return null;
            PackageSlideList? list;
            try {
                list = ReadSlideList(package, skipBlankEntries: true);
            } catch (Exception exception) when (exception is System.Xml.XmlException or InvalidDataException) {
                return null;
            }
            if (list == null) return null;
            _packageSlides ??= new Dictionary<string, PowerPointSlide>(OfficeAsciiIgnoreCaseComparer.Instance);
            var order = new List<PowerPointSlide>(list.Entries.Count);
            foreach ((_, _, string part) in list.Entries) {
                string identity = PartIdentity(part);
                if (!_packageSlides.TryGetValue(identity, out PowerPointSlide? slide)) {
                    slide = new PowerPointSlide(this, part);
                    _packageSlides.Add(identity, slide);
                }
                order.Add(slide);
            }
            return _packageSlideOrder = order;
        }

        // The slides by part identity, kept for as long as the slide order it was made from.
        private Dictionary<string, PowerPointSlide>? _slidesByPart;
        private List<PowerPointSlide>? _slidesByPartOrder;

        /// <summary>The slides by the identity of their parts, or null when the slide list cannot be read.</summary>
        private IReadOnlyDictionary<string, PowerPointSlide>? SlidesByPart() {
            if (GetPackageSlides() is not { } order) return null;
            if (_slidesByPart != null && ReferenceEquals(_slidesByPartOrder, order)) return _slidesByPart;
            var slides = new Dictionary<string, PowerPointSlide>(OfficeAsciiIgnoreCaseComparer.Instance);
            foreach (PowerPointSlide slide in order) {
                if (slide.PackagePartName is not { } part) return null;
                slides.Add(PartIdentity(part), slide);
            }
            _slidesByPartOrder = order;
            return _slidesByPart = slides;
        }

        // Marks the slide of a part that is leaving the package as removed, so nothing it holds reaches the part again.
        private void MarkPackageSlideRemoved(string slidePart) {
            if (_packageSlides != null && _packageSlides.TryGetValue(PartIdentity(slidePart), out PowerPointSlide? removed)) removed.RemovedFromPackage = true;
        }

        /// <summary>Forgets the slide order after the slide list changed; <paramref name="removedPart"/> left the package.</summary>
        private void PackageSlidesChanged(string? removedPart = null, bool retainValidatedClassicCommentParts = false) {
            _packageSlideOrder = null;
            _slidesByPart = null;
            _slidesByPartOrder = null;
            _packageSlideEntries = null;
            _packageSlideEntryIndex = null;
            if (retainValidatedClassicCommentParts) _classicCommentGraph = null;
            else ResetClassicCommentAddValidation();
            // A slide a caller still holds stops working on the package, so it can't reach a part that later takes its name.
            if (removedPart != null && _packageSlides != null && _packageSlides.TryGetValue(PartIdentity(removedPart), out PowerPointSlide? removed)) {
                removed.RemovedFromPackage = true;
                _packageSlides.Remove(PartIdentity(removedPart));
            }
        }

    }
}
