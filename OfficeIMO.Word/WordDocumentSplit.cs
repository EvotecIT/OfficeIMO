using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Cuts a Word package into pieces. Every piece starts as a copy of the whole package, so settings, theme, fonts,
    /// properties and identifiers stay as they were; the body outside the piece is removed and every story, style,
    /// list and part the remaining content no longer uses is pruned.
    /// </summary>
    internal static partial class WordDocumentSplit {
        private const int W = WordXml.W;

        private static readonly HashSet<string> StyleReferenceElements = new(StringComparer.Ordinal) {
            "pStyle", "rStyle", "tblStyle", "styleLink", "numStyleLink"
        };

        internal static IReadOnlyList<WordDocument> Split(WordDocument source, int? headingLevel) {
            byte[] package = source.CreatePackageSnapshot();
            List<(int Start, int End)> ranges;
            using (var stream = new MemoryStream(package, writable: false))
            using (var document = new SplitPackage(stream)) {
                List<OfficeXmlNode> content = GetContent(document.Body);
                ranges = headingLevel == null
                    ? GetSectionRanges(content)
                    : GetHeadingRanges(content, document.RootOf(document.FindPart(WordPackageView.StylesRelationshipType)), headingLevel.Value);
            }

            var pieces = new List<WordDocument>(ranges.Count);
            try {
                foreach ((int start, int end) in ranges) {
                    pieces.Add(CreatePiece(package, start, end));
                }
            } catch {
                foreach (WordDocument piece in pieces) piece.Dispose();
                throw;
            }

            return pieces;
        }

        private static List<OfficeXmlNode> GetContent(OfficeXmlNode body) =>
            body.Elements().Where(element => !element.Is(W, "sectPr") && element.LocalName != "extLst").ToList();

        private static OfficeXmlNode GetSectionBreak(OfficeXmlNode element) =>
            element.Is(W, "p") ? element.WChild("pPr").WChild("sectPr") : default;

        private static IEnumerable<OfficeXmlNode> StoryElements(OfficeXmlNode root, string name) =>
            WordStoryContent.Descendants(root).Where(node => node.Is(W, name));

        private static List<(int Start, int End)> GetSectionRanges(List<OfficeXmlNode> content) {
            var ranges = new List<(int, int)>();
            int start = 0;
            for (int i = 0; i < content.Count; i++) {
                if (GetSectionBreak(content[i]).Exists) {
                    ranges.Add((start, i));
                    start = i + 1;
                }
            }

            if (start < content.Count) ranges.Add((start, content.Count - 1));
            return ranges;
        }

        private static List<(int Start, int End)> GetHeadingRanges(List<OfficeXmlNode> content, OfficeXmlNode definitions, int level) {
            var styles = WordDocument.IndexHeadingStyles(definitions);
            styles.Remove(string.Empty);

            var starts = new List<int>();
            for (int i = 0; i < content.Count; i++) {
                if (content[i].Is(W, "p")) {
                    int paragraphLevel = WordDocument.GetHeadingLevel(content[i], styles);
                    if (paragraphLevel >= 1 && paragraphLevel <= level) starts.Add(i);
                }
            }

            var ranges = new List<(int, int)>();
            int firstStart = starts.Count > 0 ? starts[0] : content.Count;
            if (firstStart > 0 && content.Take(firstStart).Any(HasContent)) ranges.Add((0, firstStart - 1));
            for (int i = 0; i < starts.Count; i++) {
                int end = i + 1 < starts.Count ? starts[i + 1] - 1 : content.Count - 1;
                ranges.Add((starts[i], end));
            }

            return ranges;
        }

        private static bool HasContent(OfficeXmlNode element) =>
            element.Is(W, "tbl") || element.Is(W, "altChunk") ||
            WordStoryContent.Descendants(element).Any(node =>
                node.NamespaceId == W && node.LocalName is "altChunk" or "drawing" or "pict" or "object" ||
                WordStoryContent.IsText(node) && !string.IsNullOrWhiteSpace(node.InnerText));

        private static WordDocument CreatePiece(byte[] package, int start, int end) {
            using var source = new MemoryStream(package, writable: false);
            using var document = new SplitPackage(source);
            using var destination = new MemoryStream();
            OfficeXmlNode body = document.Body;
            CutBody(body, start, end);
            RemoveOrphanedMarkers(body);
            BalanceFields(body);
            Prune(document);
            document.Save(destination);

            destination.Position = 0;
            return WordDocument.Load(destination, new WordLoadOptions {
                AccessMode = DocumentAccessMode.ReadWrite,
                PersistenceMode = DocumentPersistenceMode.Explicit
            });
        }

        /// <summary>
        /// Keeps the elements from <paramref name="start"/> to <paramref name="end"/>. The section that holds the last
        /// element closes the body, and the first section inherits the headers and footers it had in the source.
        /// </summary>
        private static void CutBody(OfficeXmlNode body, int start, int end) {
            List<OfficeXmlNode> content = GetContent(body);
            OfficeXmlNode finalSection = body.WElements("sectPr").LastOrDefault();

            // Sections in source order: index of the closing element (or content.Count for the final one) and its properties.
            var sections = new List<(int End, OfficeXmlNode Properties)>();
            for (int i = 0; i < content.Count; i++) {
                OfficeXmlNode properties = GetSectionBreak(content[i]);
                if (properties.Exists) sections.Add((i, properties));
            }
            sections.Add((content.Count, finalSection));

            int SectionOf(int index) => sections.FindIndex(section => section.End >= index);
            int firstSection = SectionOf(start);
            int lastSection = SectionOf(end);

            OfficeXmlNode closing = sections[lastSection].Properties;
            // The original occurrence is leaving this piece. Move every node in its section properties.
            if (closing.Exists) closing.Remove();

            OfficeXmlNode first = firstSection == lastSection ? closing : sections[firstSection].Properties;
            if (first.Exists) InheritHeadersAndFooters(first, sections.Take(firstSection).Select(section => section.Properties));

            for (int i = 0; i < content.Count; i++) {
                if (i < start || i > end) content[i].Remove();
            }

            if (finalSection.Exists && finalSection != closing) finalSection.Remove();
            if (closing.Exists) InsertBeforeExtension(body, closing);
        }

        /// <summary>
        /// A section without its own header or footer reference shows the one from the previous section.
        /// The piece has no previous section, so the inherited references are written explicitly.
        /// </summary>
        private static void InheritHeadersAndFooters(OfficeXmlNode target, IEnumerable<OfficeXmlNode> earlier) {
            var inherited = new Dictionary<(string Kind, string Type), OfficeXmlNode>();
            foreach (OfficeXmlNode section in earlier) {
                foreach (OfficeXmlNode reference in section.WElements("headerReference"))
                    inherited[("headerReference", reference.WAttr("type") ?? "default")] = reference;
                foreach (OfficeXmlNode reference in section.WElements("footerReference"))
                    inherited[("footerReference", reference.WAttr("type") ?? "default")] = reference;
            }

            OfficeXmlNode anchor = target.Elements().FirstOrDefault(child => !child.Is(W, "headerReference") && !child.Is(W, "footerReference"));
            foreach (var pair in inherited) {
                bool present = target.WElements(pair.Key.Kind).Any(reference => (reference.WAttr("type") ?? "default") == pair.Key.Type);
                if (!present) target.InsertBefore(pair.Value.Clone(), anchor);
            }
        }

        private static OfficeXmlNode InsertBeforeExtension(OfficeXmlNode parent, OfficeXmlNode child) =>
            parent.InsertBefore(child, parent.Elements().FirstOrDefault(node => node.LocalName == "extLst"));

        /// <summary>Removes bookmark and comment range markers whose partner fell outside the piece.</summary>
        private static void RemoveOrphanedMarkers(OfficeXmlNode body) {
            RemoveUnpaired("bookmarkStart", "bookmarkEnd", referenceIds: null);
            var referenced = new HashSet<string>(StoryElements(body, "commentReference")
                .Select(item => item.WAttr("id")).OfType<string>(), StringComparer.Ordinal);
            RemoveUnpaired("commentRangeStart", "commentRangeEnd", referenced);

            void RemoveUnpaired(string start, string end, HashSet<string>? referenceIds) {
                var starts = StoryElements(body, start).ToList();
                var ends = StoryElements(body, end).ToList();
                var startIds = new HashSet<string>(starts.Select(node => node.WAttr("id")).OfType<string>(), StringComparer.Ordinal);
                var endIds = new HashSet<string>(ends.Select(node => node.WAttr("id")).OfType<string>(), StringComparer.Ordinal);
                RemoveWithoutPartner(starts, endIds);
                RemoveWithoutPartner(ends, startIds);

                void RemoveWithoutPartner(List<OfficeXmlNode> markers, HashSet<string> partnerIds) {
                    foreach (OfficeXmlNode marker in markers) {
                        string? id = marker.WAttr("id");
                        if (id == null || !partnerIds.Contains(id) || referenceIds?.Contains(id) == false) marker.Remove();
                    }
                }
            }
        }

        /// <summary>
        /// A complex field that started before the piece loses its separator and end marks; one that runs past the
        /// piece is closed at the end of the last paragraph.
        /// </summary>
        private static void BalanceFields(OfficeXmlNode body) {
            int depth = 0;
            foreach (OfficeXmlNode mark in StoryElements(body, "fldChar").ToList()) {
                switch (mark.WAttr("fldCharType")) {
                    case "begin":
                        depth++;
                        break;
                    default:
                        if (depth == 0) mark.Remove();
                        else if (mark.WAttr("fldCharType") == "end") depth--;
                        break;
                }
            }

            if (depth == 0) return;
            OfficeXmlNode last = StoryElements(body, "p").LastOrDefault();
            if (last.IsNone) {
                OfficeXmlNode closing = body.Elements().FirstOrDefault(node => node.Is(W, "sectPr") || node.LocalName == "extLst");
                last = body.InsertBefore(body.CreateElement(W, "p"), closing);
            }

            for (; depth > 0; depth--) {
                OfficeXmlNode run = InsertBeforeExtension(last, last.CreateElement(W, "r"));
                run.Append(run.CreateElement(W, "fldChar")).SetAttribute(W, "fldCharType", "end");
            }
        }

        private static void Prune(SplitPackage package) {
            HashSet<string> originallyReachable = package.ReachableParts();
            OfficeXmlNode document = package.Document;
            PruneRelationships(package, package.MainPart, document);
            PruneNotes(package, WordPackageView.FootnotesRelationshipType, "footnote", "footnoteReference");
            PruneNotes(package, WordPackageView.EndnotesRelationshipType, "endnote", "endnoteReference");
            PruneComments(package);
            UnwrapBrokenLinks(package);
            PrunePeople(package);
            PruneStylesAndNumbering(package);
            package.RemoveUnreachableParts(originallyReachable);
        }

        /// <summary>
        /// A link to a bookmark that is now in another piece keeps its text but stops being a link. Bookmarks are looked
        /// up in every story the piece kept, since notes and comments can hold link targets too.
        /// </summary>
        private static void UnwrapBrokenLinks(SplitPackage package) {
            List<OfficeXmlNode> stories = RetainedStories(package).ToList();
            var bookmarkNames = new HashSet<string>(stories.SelectMany(story => StoryElements(story, "bookmarkStart"))
                .Select(node => node.WAttr("name")).OfType<string>(), StringComparer.Ordinal);
            foreach (OfficeXmlNode link in stories.SelectMany(story => StoryElements(story, "hyperlink")).ToList()) {
                if (link.Attribute(WordXml.R, "id") == null && link.WAttr("anchor") is string anchor && !bookmarkNames.Contains(anchor)) {
                    OfficeXmlTree tree = link.Tree!;
                    int parent = tree.ParentOf(link.Node);
                    for (int child = tree.FirstChildOf(link.Node); child != OfficeXmlTree.NoNode;) {
                        int next = tree.NextSiblingOf(child);
                        tree.Remove(child);
                        tree.InsertBefore(parent, child, link.Node);
                        child = next;
                    }
                    link.Remove();
                }
            }
        }

        /// <summary>Removes reviewers who do not appear in any retained story.</summary>
        private static void PrunePeople(SplitPackage package) {
            string? part = package.FindPart(SplitPackage.PeopleRelationshipType);
            OfficeXmlNode people = package.RootOf(part);
            if (part == null || people.IsNone) return;

            var authors = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode story in RetainedStories(package)) {
                foreach (OfficeXmlNode element in story.DescendantElements()) {
                    if (ReadAttribute(element, "author") is string author) authors.Add(author);
                }
            }

            foreach (OfficeXmlNode person in people.Elements().ToList()) {
                if (person.LocalName == "person" && (ReadAttribute(person, "author") is not string author || !authors.Contains(author)))
                    person.Remove();
            }
            if (!people.Elements().Any()) package.RemoveTargetRelationship(package.MainPart, part);
        }

        /// <summary>
        /// Keeps relationships referenced by the surviving markup, including opaque compatibility branches.
        /// Removing unreferenced explicit relationships leaves implicit document settings and metadata in place.
        /// </summary>
        private static void PruneRelationships(SplitPackage package, string part, OfficeXmlNode root) {
            if (root.IsNone) return;
            var referenced = new HashSet<string>(StringComparer.Ordinal);
            var attributes = new List<OfficeXmlAttribute>();
            foreach (OfficeXmlNode element in root.DescendantElements()) {
                if (!element.HasAttributes) continue;
                element.CollectAttributes(attributes);
                foreach (OfficeXmlAttribute attribute in attributes) referenced.Add(attribute.Value);
                attributes.Clear();
            }

            foreach (var relationship in package.Relationships(part).ToList()) {
                if ((relationship.Target == null || SplitPackage.IsRemovableRelationship(relationship.Type)) &&
                    relationship.Element.Attribute("Id") is string id && !referenced.Contains(id)) {
                    relationship.Element.Remove();
                }
            }
        }

        private static void PruneNotes(SplitPackage package, string type, string noteName, string referenceName) {
            string? part = package.FindPart(type);
            OfficeXmlNode notes = package.RootOf(part);
            if (part == null || notes.IsNone) return;
            var used = new HashSet<long>(package.Document.DescendantElements(W, referenceName)
                .Select(reference => OfficeXmlViewValues.ParseInt64(reference.WAttr("id"))).OfType<long>());
            foreach (OfficeXmlNode note in notes.WElements(noteName).ToList()) {
                // Separator and continuation notes are referenced by settings instead of the main story.
                if (note.WAttr("type") == null && (OfficeXmlViewValues.ParseInt64(note.WAttr("id")) is not long id || !used.Contains(id)))
                    note.Remove();
            }

            PruneRelationships(package, part, notes);
        }

        private static void PruneComments(SplitPackage package) {
            string? part = package.FindPart(WordPackageView.CommentsRelationshipType);
            OfficeXmlNode comments = package.RootOf(part);
            if (part == null || comments.IsNone) return;

            var used = new HashSet<string>(RetainedStories(package, includeComments: false)
                .SelectMany(story => story.DescendantElements(W, "commentReference"))
                .Select(node => node.WAttr("id")).OfType<string>(), StringComparer.Ordinal);

            // Replies are threaded through commentsExtended and may have no anchor of their own.
            var parents = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            OfficeXmlNode extended = package.RootOf(package.FindPart(SplitPackage.CommentsExtendedRelationshipType));
            foreach (OfficeXmlNode entry in extended.Elements()) {
                if (ReadAttribute(entry, "paraId") is string paragraph && ReadAttribute(entry, "paraIdParent") is string parent)
                    parents[paragraph] = parent;
            }

            var keptParagraphs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            List<OfficeXmlNode> all = comments.WElements("comment").ToList();
            var kept = new HashSet<OfficeXmlNode>();
            bool added;
            do {
                added = false;
                foreach (OfficeXmlNode comment in all) {
                    if (kept.Contains(comment)) continue;
                    var paragraphIds = comment.WElements("p").Select(item => ReadAttribute(item, "paraId"))
                        .OfType<string>().ToList();
                    bool isUsed = comment.WAttr("id") is string id && used.Contains(id);
                    bool isReply = paragraphIds.Any(paragraph => parents.TryGetValue(paragraph, out string? parent) && keptParagraphs.Contains(parent));
                    if (!isUsed && !isReply) continue;
                    kept.Add(comment);
                    keptParagraphs.UnionWith(paragraphIds);
                    added = true;
                }
            } while (added);

            foreach (OfficeXmlNode comment in all) if (!kept.Contains(comment)) comment.Remove();
            PruneRelationships(package, part, comments);
            RemoveEntries(extended, entry => ReadAttribute(entry, "paraId") is string id && keptParagraphs.Contains(id));

            OfficeXmlNode ids = package.RootOf(package.FindPart(SplitPackage.CommentsIdsRelationshipType));
            RemoveEntries(ids, entry => ReadAttribute(entry, "paraId") is string id && keptParagraphs.Contains(id));
            var durableIds = new HashSet<string>(ids.Elements().Select(entry => ReadAttribute(entry, "durableId")).OfType<string>(),
                StringComparer.OrdinalIgnoreCase);
            OfficeXmlNode extensible = package.RootOf(package.FindPart(SplitPackage.CommentsExtensibleRelationshipType));
            RemoveEntries(extensible, entry => ReadAttribute(entry, "durableId") is string id && durableIds.Contains(id));
        }

        private static void RemoveEntries(OfficeXmlNode root, Func<OfficeXmlNode, bool> keep) {
            foreach (OfficeXmlNode entry in root.Elements().ToList()) {
                if ((ReadAttribute(entry, "paraId") != null || ReadAttribute(entry, "durableId") != null) && !keep(entry))
                    entry.Remove();
            }
        }

        private static string? ReadAttribute(OfficeXmlNode element, string localName) =>
            element.Attributes().FirstOrDefault(attribute => attribute.LocalName == localName).Value;

        private static IEnumerable<OfficeXmlNode> RetainedStories(SplitPackage package, bool includeComments = true) {
            yield return package.Document;
            foreach (string part in package.StoryPartNames()) {
                OfficeXmlNode root = package.RootOf(part);
                if (root.Exists) yield return root;
            }
            if (includeComments) {
                OfficeXmlNode comments = package.RootOf(package.FindPart(WordPackageView.CommentsRelationshipType));
                if (comments.Exists) yield return comments;
            }
        }

        /// <summary>
        /// Keeps the styles and lists the remaining stories use, the styles they depend on, and the default styles.
        /// Styles and lists refer to each other, so both are resolved together until nothing new is found.
        /// </summary>
        private static void PruneStylesAndNumbering(SplitPackage package) {
            OfficeXmlNode styles = package.RootOf(package.FindPart(WordPackageView.StylesRelationshipType));
            string? numberingPart = package.FindPart(WordPackageView.NumberingRelationshipType);
            OfficeXmlNode numbering = package.RootOf(numberingPart);

            var stylesById = WordDocument.IndexHeadingStyles(styles);
            stylesById.Remove(string.Empty);
            var instances = IndexNumbering(numbering, "num", "numId");
            var abstracts = IndexNumbering(numbering, "abstractNum", "abstractNumId");
            var usedStyles = new HashSet<string>(StringComparer.Ordinal);
            var usedNumbers = new HashSet<int>();
            var usedAbstracts = new HashSet<int>();
            var pendingStyles = new Queue<string>();
            var pendingElements = new Queue<OfficeXmlNode>(RetainedStories(package));
            foreach (KeyValuePair<string, OfficeXmlNode> style in stylesById) {
                if (WordXml.ParseOnOff(style.Value.WAttr("default")) == true) pendingStyles.Enqueue(style.Key);
            }

            while (pendingStyles.Count > 0 || pendingElements.Count > 0) {
                while (pendingElements.Count > 0) {
                    OfficeXmlNode root = pendingElements.Dequeue();
                    // Keep definitions referenced by opaque compatibility markup, which survives the operation.
                    foreach (OfficeXmlNode element in root.DescendantElements()) {
                        if (element.NamespaceId != W) continue;
                        if (StyleReferenceElements.Contains(element.LocalName) && element.WVal() is { Length: > 0 } styleId) {
                            pendingStyles.Enqueue(styleId);
                        } else if (element.LocalName == "numId" && element.WInt32("val") is int numberId && numberId > 0 &&
                            usedNumbers.Add(numberId) && instances.TryGetValue(numberId, out OfficeXmlNode instance)) {
                            pendingElements.Enqueue(instance);
                            // Definitions referenced by inactive branches must survive with those branches.
                            foreach (OfficeXmlNode reference in instance.DescendantElements(W, "abstractNumId")) {
                                if (reference.WInt32("val") is int abstractId && usedAbstracts.Add(abstractId) &&
                                    abstracts.TryGetValue(abstractId, out OfficeXmlNode definition)) {
                                    pendingElements.Enqueue(definition);
                                }
                            }
                        }
                    }
                }

                while (pendingStyles.Count > 0) {
                    string id = pendingStyles.Dequeue();
                    if (!usedStyles.Add(id) || !stylesById.TryGetValue(id, out OfficeXmlNode style)) continue;
                    foreach (string? related in new[] { style.WChild("basedOn").WVal(), style.WChild("link").WVal(), style.WChild("next").WVal() }) {
                        if (!string.IsNullOrEmpty(related)) pendingStyles.Enqueue(related!);
                    }
                    pendingElements.Enqueue(style);
                }
            }

            foreach (KeyValuePair<string, OfficeXmlNode> style in stylesById) {
                if (!usedStyles.Contains(style.Key)) style.Value.Remove();
            }

            if (numberingPart == null || numbering.IsNone) return;
            RemoveUnusedNumbering(numbering, "num", "numId", usedNumbers);
            RemoveUnusedNumbering(numbering, "abstractNum", "abstractNumId", usedAbstracts);
            var usedPictureBullets = new HashSet<int>(numbering.DescendantElements(W, "lvlPicBulletId")
                .Select(item => item.WInt32("val")).OfType<int>());
            RemoveUnusedNumbering(numbering, "numPicBullet", "numPicBulletId", usedPictureBullets);
            PruneRelationships(package, numberingPart, numbering);
        }

        private static Dictionary<int, OfficeXmlNode> IndexNumbering(OfficeXmlNode numbering, string name, string attribute) {
            var index = new Dictionary<int, OfficeXmlNode>();
            foreach (OfficeXmlNode element in numbering.WElements(name)) {
                if (element.WInt32(attribute) is int id && !index.ContainsKey(id)) index.Add(id, element);
            }
            return index;
        }

        private static void RemoveUnusedNumbering(OfficeXmlNode numbering, string name, string attribute, HashSet<int> used) {
            foreach (OfficeXmlNode element in numbering.WElements(name).ToList()) {
                if (element.WInt32(attribute) is not int id || !used.Contains(id)) element.Remove();
            }
        }
    }
}
