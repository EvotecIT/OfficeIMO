using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Whole-content tracked changes for paragraphs the word diff can't split (fields, hyperlinks, math): the source
    // paragraph's content goes in as deleted runs and the target paragraph's runs are marked inserted, each keeping its
    // formatting and the hyperlinks, simple fields and custom markup around it.
    public static partial class WordDocumentComparer {
        // Run-level containers: a revision wraps the runs inside them, since w:ins and w:del can't hold them.
        private static readonly HashSet<string> TrackedContentContainers = new(StringComparer.Ordinal) {
            "hyperlink", "fldSimple", "smartTag", "customXml", "sdt", "sdtContent", "dir", "bdo"
        };

        // Markers and existing revisions a deleted copy leaves out: the target keeps its own markers, and source content
        // that was already deleted isn't part of the source text.
        private static readonly HashSet<string> DeletedCopyDroppedElements = new(StringComparer.Ordinal) {
            "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "permStart", "permEnd", "proofErr",
            "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
            "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd",
            "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd", "customXmlMoveToRangeStart", "customXmlMoveToRangeEnd",
            "del", "moveFrom"
        };

        // Content control properties that belong to the source document: its control id and its binding to the source's
        // custom XML parts. A deleted copy keeps the rest, so rejecting the change restores the control as it was.
        private static readonly HashSet<string> DeletedCopyDroppedControlProperties = new(StringComparer.Ordinal) { "id", "dataBinding" };

        // Run content that stands for something kept elsewhere (a picture, a note, a comment). It is left out of deleted
        // copies, whose references would name the source document's notes and comments. A picture is kept, with the
        // parts it uses copied, when it moved or when its whole paragraph was deleted.
        private static readonly HashSet<string> AnchoredRunContent = new(StringComparer.Ordinal) {
            "drawing", "pict", "object", "footnoteReference", "endnoteReference", "commentReference", "annotationRef"
        };

        // Anchored content an inserted run keeps outside the insertion: pictures, which the image comparison tracks, and
        // comment references, since comment findings are reported only. Note references are tracked with their text.
        private static readonly HashSet<string> UntrackedInsertedRunContent = new(StringComparer.Ordinal) {
            "drawing", "pict", "object", "commentReference", "annotationRef"
        };

        private static readonly HashSet<string> PictureRunContent = new(StringComparer.Ordinal) { "drawing", "pict", "object" };

        /// <summary>
        /// Tracks <paramref name="targetParagraph"/>'s content as inserted and, when there is a source paragraph, puts
        /// that paragraph's content before it as deleted, so accepting every change gives the target paragraph and
        /// rejecting every change gives the source one, with their formatting, hyperlinks and fields.
        /// </summary>
        private static void RewriteParagraphWithTrackedContent(OfficeXmlNode sourceParagraph, OfficeXmlNode targetParagraph, WordComparisonOptions options, bool keepPictures = false) {
            DateTimeOffset date = options.RevisionDate ?? DateTimeOffset.UtcNow;
            ExpandSimpleFields(targetParagraph);
            OfficeXmlNode firstContent = default;
            foreach (OfficeXmlNode child in targetParagraph.Children().ToList()) {
                if (child.Is(W, "pPr")) continue;
                if (firstContent.IsNone) firstContent = child;
            }

            WrapTrackedContent(targetParagraph, "ins", options, date);
            if (sourceParagraph.IsNone) return;

            OfficeXmlNode before = firstContent.IsNone ? default : TopLevelChild(targetParagraph, firstContent);
            foreach (OfficeXmlNode copy in CreateDeletedContent(sourceParagraph, targetParagraph, options, date, keepPictures: keepPictures)) {
                targetParagraph.InsertBefore(copy, before);
            }
        }

        /// <summary>
        /// Copies of <paramref name="sourceParagraph"/>'s content made for <paramref name="context"/>'s part, as deleted
        /// runs: text becomes deleted text, relationships are copied to the target part, and markers are left out.
        /// Pictures are left to the image pass unless <paramref name="keepPictures"/> is set.
        /// </summary>
        private static List<OfficeXmlNode> CreateDeletedContent(OfficeXmlNode sourceParagraph, OfficeXmlNode context, WordComparisonOptions options, DateTimeOffset date, string revisionName = "del", bool keepPictures = false) =>
            CreateDeletedCopies(sourceParagraph.Children().ToList().Where(child => !child.Is(W, "pPr")), sourceParagraph, context, options, date, revisionName, keepPictures);

        /// <summary>
        /// Copies of source content made for <paramref name="context"/>'s part and wrapped in <paramref name="revisionName"/>:
        /// a <c>w:del</c> holds deleted text, a <c>w:moveFrom</c> keeps its text as Word writes moved text.
        /// </summary>
        private static List<OfficeXmlNode> CreateDeletedCopies(IEnumerable<OfficeXmlNode> sourceNodes, OfficeXmlNode sourceContext, OfficeXmlNode context, WordComparisonOptions options, DateTimeOffset date, string revisionName = "del", bool keepPictures = false) {
            WordPartView? sourcePart = WordPackageView.OwnedPartContaining(sourceContext);
            WordPartView? targetPart = WordPackageView.OwnedPartContaining(context);
            var holder = context.CreateElement(W, "p");
            var boxes = RedlineStories.Active?.Boxes;
            bool moved = boxes?.Restores(sourceContext) == true;
            foreach (OfficeXmlNode child in sourceNodes) {
                if (child.NamespaceId == W && DeletedCopyDroppedElements.Contains(child.LocalName) && !(moved && IsPermission(child)) &&
                    child.LocalName is not ("bookmarkStart" or "bookmarkEnd" or "commentRangeStart" or "commentRangeEnd")) {
                    continue;
                }
                var copy = holder.Append(ImportWordDiffElement(holder, child));
                if (keepPictures) RedlineStories.Active?.TrackPictureCopies(child, copy);
            }

            PrepareDeletedCopy(holder, sourcePart, targetPart, deletedText: revisionName == "del", RedlineStories.Active, keepPictures, moved ? boxes?.Permissions : null);
            WrapTrackedContent(holder, revisionName, options, date);
            // A kept text box holds deleted text too: Word can't open deleted text outside a revision, so its paragraphs'
            // runs are wrapped as well.
            foreach (OfficeXmlNode box in holder.Descendants(W, "txbxContent").ToList()) {
                foreach (OfficeXmlNode paragraph in box.Children(W, "p").ToList()) WrapTrackedContent(paragraph, revisionName, options, date);
            }
            if (keepPictures) WrapUntrackedRuns(holder, revisionName, options, date);
            KeepOnlyTrackedContent(holder, revisionName);
            List<OfficeXmlNode> content = holder.Children().ToList();
            foreach (OfficeXmlNode child in content) child.Remove();
            return content;
        }

        // A binding stays on a deleted copy when the target still holds the custom XML it points at, so rejecting the
        // change restores a bound control; otherwise it would name data the target doesn't have.
        private static bool HasBindingStore(WordPartView? main, OfficeXmlNode binding) {
            string? storeItemId = binding.Attribute(W, "storeItemID");
            if (string.IsNullOrWhiteSpace(storeItemId) || main == null) return false;
            return main.Parts(WordPackageView.CustomXmlRelationshipType).Any(part =>
                string.Equals(WordXmlNodes.Attribute(part.FirstPart(WordPackageView.CustomXmlPropertiesRelationshipType)?.Root ?? default, CustomXmlPropertiesNamespace, "itemID"),
                    storeItemId, StringComparison.OrdinalIgnoreCase));
        }

        private const string CustomXmlPropertiesNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";

        private static void PrepareDeletedCopy(OfficeXmlNode holder, WordPartView? sourcePart, WordPartView? targetPart, bool deletedText, RedlineStories? stories, bool keepPictures, Dictionary<string, string>? permissions) {
            ExpandSimpleFields(holder);
            foreach (OfficeXmlNode element in holder.DescendantElements(excludeUnknownContent: false).ToArray()) {
                // The holder is detached, so check that the element is still in it rather than attached to a part.
                if (!element.IsInside(holder)) continue;
                if (element.NamespaceId == W && element.LocalName is "bookmarkStart" or "bookmarkEnd" &&
                    CarryDeletedBookmark(element, sourcePart, targetPart)) {
                    continue;
                }
                if (IsCommentMarker(element) && CarryCommentMarker(element, targetPart)) continue;
                if (permissions != null && IsPermission(element) && element.Attribute(W, "id") is { } sourceId &&
                    permissions.TryGetValue(sourceId, out var mapped)) {
                    element.SetAttribute(W, "id", mapped);
                    continue;
                }
                if (element.NamespaceId == W && DeletedCopyDroppedElements.Contains(element.LocalName)) {
                    element.Remove();
                } else if (element.Parent.Is(W, "sdtPr") && DeletedCopyDroppedControlProperties.Contains(element.LocalName) &&
                           !(element.LocalName == "dataBinding" && HasBindingStore(targetPart?.Package.Main, element))) {
                    element.Remove();
                } else if (deletedText && element.NamespaceId == W && element.LocalName is "footnoteReference" or "endnoteReference" &&
                           element.Parent.Is(W, "r") && stories?.KeepDeletedNoteReference(element, sourcePart) is { } noteId) {
                    // A deleted reference to a note the target doesn't have names a deleted copy of the note.
                    element.SetAttribute(W, "id", noteId);
                } else if (element.NamespaceId == W && AnchoredRunContent.Contains(element.LocalName) && element.Parent.Is(W, "r") &&
                           (deletedText || !PictureRunContent.Contains(element.LocalName)) && !(keepPictures && PictureRunContent.Contains(element.LocalName))) {
                    OfficeXmlNode run = element.Parent;
                    element.Remove();
                    if (!run.Children().ToList().Any(child => !child.Is(W, "rPr"))) run.Remove();
                } else if (element.NamespaceId == W && element.LocalName is "ins" or "moveTo") {
                    // Content the source inserted is part of the source text.
                    element.Tree?.UnwrapElement(element.Node);
                } else if (deletedText && (element.Is(W, "t") || element.Is(W, "instrText"))) {
                    OfficeXmlNode deleted = element.Parent.CreateElement(W, element.LocalName == "t" ? "delText" : "delInstrText");
                    deleted.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                    deleted.SetInnerText(element.InnerText);
                    element.InsertAfterSelf(deleted);
                    element.Remove();
                }
            }

            // Hyperlinks and other relationship references point at the source part's relationships: copy each one to
            // the target part, or drop the reference when it can't be copied (a hyperlink then keeps its text, and a
            // picture whose part can't be copied is left out).
            foreach (OfficeXmlNode element in holder.DescendantElements(excludeUnknownContent: false).ToArray()) {
                if (!element.IsInside(holder)) continue;
                foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                    if (!string.Equals(attribute.NamespaceUri, OfficeRelationshipNamespace, StringComparison.Ordinal)) continue;
                    string? copied = sourcePart != null && targetPart != null && !string.IsNullOrWhiteSpace(attribute.Value)
                        ? CopyRelationship(sourcePart, targetPart, attribute.Value)
                        : null;
                    if (copied == null && PictureRunOf(element) is { Exists: true } pictureRun) {
                        pictureRun.Remove();
                        break;
                    }
                    element.RemoveAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName);
                    if (copied != null) element.SetAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName, copied);
                }
            }

            // Kept pictures are copies of drawings the source still holds; give them ids the target doesn't use.
            // A part found from its node reads the package on its own, without the document, so the redline's target is used.
            if (keepPictures && (stories?.Target ?? targetPart?.Package) is { } package) {
                if (package.Document is { } document) WordDrawingIdAllocator.Reassign(document, holder);
                RefreshClonedVmlIds(package, holder);
            }
        }

        /// <summary>The run holding the picture, chart or embedded object <paramref name="element"/> is part of, if any.</summary>
        private static OfficeXmlNode PictureRunOf(OfficeXmlNode element) {
            for (OfficeXmlNode node = element; node.Exists; node = node.Parent) {
                if (node.NamespaceId == W && PictureRunContent.Contains(node.LocalName) && node.Parent.Is(W, "r")) return node.Parent;
            }
            return default;
        }

        /// <summary>
        /// Rewrites simple fields as complex fields, so the instruction sits in a run that is tracked with the result:
        /// a simple field only tracks its result, and resolving the revision would leave its instruction to be updated.
        /// </summary>
        private static void ExpandSimpleFields(OfficeXmlNode container) {
            foreach (OfficeXmlNode field in container.DescendantElements(excludeUnknownContent: false).Where(element => element.Is(W, "fldSimple")).ToArray()) {
                if (!field.IsInside(container)) continue;
                OfficeXmlNode properties = field.DescendantElements(excludeUnknownContent: false)
                    .FirstOrDefault(element => element.Is(W, "rPr") && element.Parent.Is(W, "r"));
                OfficeXmlNode parent = field.Parent;

                OfficeXmlNode begin = AddFieldRun("fldChar", field);
                begin.Child(W, "fldChar").SetAttribute(W, "fldCharType", "begin");
                foreach (string name in new[] { "fldLock", "dirty" }) {
                    if (field.Attribute(W, name) is { } value) begin.Child(W, "fldChar").SetAttribute(W, name, value);
                }
                OfficeXmlNode instruction = AddFieldRun("instrText", field).Child(W, "instrText");
                instruction.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
                instruction.SetInnerText(field.Attribute(W, "instr") ?? string.Empty);
                AddFieldRun("fldChar", field).Child(W, "fldChar").SetAttribute(W, "fldCharType", "separate");
                foreach (OfficeXmlNode child in field.Children().ToList()) {
                    field.Tree!.MoveWithLeadingMarkup(child.Node, parent.Node, field.Node);
                }
                AddFieldRun("fldChar", field).Child(W, "fldChar").SetAttribute(W, "fldCharType", "end");
                field.Remove();

                OfficeXmlNode AddFieldRun(string content, OfficeXmlNode before) {
                    OfficeXmlNode run = parent.InsertBefore(parent.CreateElement(W, "r"), before);
                    if (properties.Exists) {
                        OfficeXmlNode copy = run.Append(ImportWordDiffElement(run, properties));
                        copy.RemoveChildren(W, "rPrChange");
                    }
                    run.Append(run.CreateElement(W, content));
                    return run;
                }
            }
        }

        /// <summary>
        /// Wraps each stretch of runs (and math) directly in <paramref name="container"/>, or inside its hyperlinks,
        /// fields and custom markup, in a <c>w:ins</c> or <c>w:del</c>. Runs that only anchor a picture, note or
        /// comment, and content already tracked, are left as they are.
        /// </summary>
        private static void WrapTrackedContent(OfficeXmlNode container, string revisionName, WordComparisonOptions options, DateTimeOffset date) {
            OfficeXmlNode wrapper = default;
            foreach (OfficeXmlNode child in container.Children().ToList()) {
                if (IsTrackableContent(child)) {
                    if (wrapper.IsNone || wrapper.NextSibling != child) {
                        wrapper = container.InsertBefore(container.CreateElement(W, revisionName), child);
                        SetRevisionAttributes(wrapper, options.RevisionAuthor, date);
                    }
                    container.Tree!.MoveWithLeadingMarkup(child.Node, wrapper.Node, OfficeXmlTree.NoNode);
                    continue;
                }

                if (child.NamespaceId == W && TrackedContentContainers.Contains(child.LocalName)) {
                    WrapTrackedContent(child, revisionName, options, date);
                }
            }
        }

        /// <summary>
        /// Removes what the revision wrappers didn't take from a deleted copy (alternate content, unknown markup), so
        /// nothing of the source stays visible once the deletion is accepted.
        /// </summary>
        private static void KeepOnlyTrackedContent(OfficeXmlNode container, string revisionName) {
            foreach (OfficeXmlNode child in container.Children().ToList()) {
                if (child.Is(W, revisionName) || IsPermission(child) || child.Is(W, "bookmarkStart") || child.Is(W, "bookmarkEnd") ||
                    child.Is(W, "commentRangeStart") || child.Is(W, "commentRangeEnd") || IsCommentReferenceRun(child)) {
                    continue;
                }
                // Compatibility markup holds tracked runs too when a copy keeps its pictures: it stays while a branch does.
                if (child.Is(Mc, "AlternateContent")) {
                    KeepOnlyTrackedContent(child, revisionName);
                    // Compatibility markup whose choice went keeps none of it: its fallback wasn't what the source showed.
                    if (child.Child(Mc, "Choice").Exists && child.DescendantElements(W, revisionName).Any()) continue;
                    child.Remove();
                    continue;
                }
                // Every branch stays, emptied or not, so a consumer still picks the branch the source showed.
                if (child.Is(Mc, "Choice") || child.Is(Mc, "Fallback")) {
                    KeepOnlyTrackedContent(child, revisionName);
                    continue;
                }
                if (child.NamespaceId == W && TrackedContentContainers.Contains(child.LocalName)) {
                    KeepOnlyTrackedContent(child, revisionName);
                    // A hyperlink can contain just an anchor. Keep the wrapper when
                    // its carried markers survived, even without a text revision.
                    if (child.DescendantElements(excludeUnknownContent: false).Any(node =>
                        node.Is(W, revisionName) || IsCommentMarker(node) ||
                        node.Is(W, "bookmarkStart") || node.Is(W, "bookmarkEnd"))) continue;
                }
                if (child.NamespaceId == W && child.LocalName.EndsWith("Pr", StringComparison.Ordinal)) continue;
                child.Remove();
            }
        }

        /// <summary>
        /// Puts every run of <paramref name="content"/> not yet in a revision, pictures included, in a
        /// <paramref name="revisionName"/>: for content no image pass sees, such as a story the redline writes itself.
        /// </summary>
        private static void WrapUntrackedRuns(OfficeXmlNode content, string revisionName, WordComparisonOptions options, DateTimeOffset date, Func<OfficeXmlNode, bool>? include = null) {
            foreach (OfficeXmlNode run in content.DescendantElements(W, "r").ToList()) {
                if (IsInRevision(run, content) || include != null && !include(run)) continue;
                OfficeXmlNode wrapper = run.Parent.InsertBefore(run.CreateElement(W, revisionName), run);
                SetRevisionAttributes(wrapper, options.RevisionAuthor, date);
                run.Tree!.MoveWithLeadingMarkup(run.Node, wrapper.Node, OfficeXmlTree.NoNode);
            }
        }

        // A text box is a story of its own: a revision around the run that holds the shape doesn't cover the text inside it,
        // and Word stops loading a document whose text box holds deleted text outside a revision of its own.
        private static bool IsInRevision(OfficeXmlNode node, OfficeXmlNode stop) {
            for (OfficeXmlNode parent = node.Parent; parent.Exists && parent != stop; parent = parent.Parent) {
                if (parent.Is(W, "txbxContent")) return false;
                if (parent.Is(W, "ins") || parent.Is(W, "del") || parent.Is(W, "moveTo") || parent.Is(W, "moveFrom")) return true;
            }

            return false;
        }

        private static bool IsTrackableContent(OfficeXmlNode node) {
            if (node.Is(W, "r")) {
                bool anchored = false;
                foreach (OfficeXmlNode content in node.Children()) {
                    if (content.Is(W, "rPr")) continue;
                    if (content.NamespaceId != W || !UntrackedInsertedRunContent.Contains(content.LocalName)) return true;
                    anchored = true;
                }
                return !anchored;
            }

            return node.NamespaceId == OfficeXmlNamespaces.Math && node.LocalName is "oMath" or "oMathPara";
        }

        /// <summary>The hyperlinks of a document in the order the comparison numbers them.</summary>
        private static List<OfficeXmlNode> GetRedlineHyperlinks(WordPackageView document) {
            var hyperlinks = new List<OfficeXmlNode>();
            if (document.Main is not { } mainPart) return hyperlinks;
            foreach (WordFieldInventory.NodeFieldRoot root in WordFieldInventory.EnumerateFieldRoots(mainPart)) {
                foreach (OrderedElement ordered in EnumerateDescendantsWithOrder(root.Root, GetFeatureOrderBase(root.LocationKind))) {
                    if (ordered.Element.Is(W, "hyperlink")) hyperlinks.Add(ordered.Element);
                }
            }
            return hyperlinks;
        }

        /// <summary>
        /// Tracks a hyperlink whose address or other properties changed while its text didn't, as Word does: the source
        /// hyperlink as deleted and the target one as inserted. Hyperlinks in paragraphs already rewritten are left as
        /// they are, since the rewrite tracked them.
        /// </summary>
        private static HashSet<WordComparisonFinding> ApplyHyperlinkFindings(WordPackageView target, List<OfficeXmlNode> sourceHyperlinks, List<OfficeXmlNode> targetHyperlinks, WordComparisonResult result, WordComparisonOptions options) {
            var tracked = new HashSet<WordComparisonFinding>();
            var changedLinkCopies = new HashSet<OfficeXmlNode>();
            DateTimeOffset date = options.RevisionDate ?? DateTimeOffset.UtcNow;
            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) || finding.Scope != WordComparisonScope.Hyperlink) continue;
                if (finding.ChangeKind == WordComparisonChangeKind.Inserted) {
                    // An added link is tracked when the paragraph rewrite marked its text inserted.
                    if (finding.TargetIndex is int inserted && inserted >= 0 && inserted < targetHyperlinks.Count &&
                        (RedlineStories.Active?.RewrittenLinks.Contains(targetHyperlinks[inserted]) == true ||
                         targetHyperlinks[inserted].IsAttached && IsTrackedAlready(targetHyperlinks[inserted]))) {
                        tracked.Add(finding);
                    }
                    continue;
                }
                if (finding.ChangeKind != WordComparisonChangeKind.Modified ||
                    finding.SourceIndex is not int sourceIndex || sourceIndex < 0 || sourceIndex >= sourceHyperlinks.Count ||
                    finding.TargetIndex is not int targetIndex || targetIndex < 0 || targetIndex >= targetHyperlinks.Count) {
                    continue;
                }

                OfficeXmlNode targetLink = targetHyperlinks[targetIndex];
                // The word diff kept a link both paragraphs have, or already deleted the source's.
                if (targetLink.IsAttached && !IsTrackedAlready(targetLink) &&
                    (RedlineStories.Active?.RewrittenLinks.Contains(sourceHyperlinks[sourceIndex]) == true ||
                     IsSameLink(sourceHyperlinks[sourceIndex], targetLink))) {
                    tracked.Add(finding);
                    continue;
                }
                bool written = RedlineStories.Active?.RewrittenLinks.Contains(targetLink) == true;
                if (!targetLink.IsAttached || IsTrackedAlready(targetLink) ||
                    RestorationAnchor(targetLink).IsNone) {
                    if (targetLink.IsAttached || written) tracked.Add(finding);
                    continue;
                }

                List<OfficeXmlNode> deleted = CreateDeletedCopies(new[] { sourceHyperlinks[sourceIndex] }, sourceHyperlinks[sourceIndex], targetLink, options, date);
                WrapTrackedContent(targetLink, "ins", options, date);
                foreach (OfficeXmlNode copy in deleted) {
                    targetLink.Parent.InsertBefore(copy, targetLink);
                    changedLinkCopies.Add(copy);
                }
                tracked.Add(finding);
            }

            // A removed link is tracked when its text went in as a deleted copy of a link. Copies made above for changed
            // links don't count, and each copy accounts for one removed link. The word diff notes the links it wrote as fields.
            HashSet<OfficeXmlNode>? rewritten = RedlineStories.Active?.RewrittenLinks;
            var deletedLinkTexts = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (OfficeXmlNode link in GetRedlineHyperlinks(target)) {
                if (changedLinkCopies.Contains(link) || !(HasDescendant(link, W, "del") || HasDescendant(link, W, "moveFrom"))) continue;
                deletedLinkTexts[link.InnerText] = deletedLinkTexts.TryGetValue(link.InnerText, out int count) ? count + 1 : 1;
            }
            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) || finding.Scope != WordComparisonScope.Hyperlink ||
                    finding.ChangeKind != WordComparisonChangeKind.Deleted ||
                    finding.SourceIndex is not int deleted || deleted < 0 || deleted >= sourceHyperlinks.Count) {
                    continue;
                }
                if (rewritten?.Contains(sourceHyperlinks[deleted]) == true) {
                    tracked.Add(finding);
                } else if (deletedLinkTexts.TryGetValue(sourceHyperlinks[deleted].InnerText, out int remaining) && remaining > 0) {
                    deletedLinkTexts[sourceHyperlinks[deleted].InnerText] = remaining - 1;
                    tracked.Add(finding);
                }
            }

            return tracked;
        }

        private static bool IsTrackedAlready(OfficeXmlNode element) {
            for (OfficeXmlNode ancestor = element.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
                if (ancestor.NamespaceId == W && ancestor.LocalName is "ins" or "del" or "moveFrom" or "moveTo") return true;
                if (ancestor.Is(W, "p")) break;
            }
            return HasDescendant(element, W, "ins") || HasDescendant(element, W, "del");
        }

        /// <summary>
        /// Adds the hyperlink findings the story pass tracked: links in a header, footer or note it copied as deleted
        /// or rewrote as inserted, whose revisions it wrote with the rest of that story.
        /// </summary>
        private static void AddStoryTrackedHyperlinks(RedlineStories stories, List<OfficeXmlNode> sourceHyperlinks, List<OfficeXmlNode> targetHyperlinkRoots, WordComparisonResult result, WordComparisonOptions options, HashSet<WordComparisonFinding> tracked) {
            foreach (WordComparisonFinding finding in result.Findings) {
                if (finding.Scope != WordComparisonScope.Hyperlink || !ShouldTrackFinding(finding, options) || tracked.Contains(finding)) continue;
                bool deleted = finding.SourceIndex is int sourceIndex && sourceIndex >= 0 && sourceIndex < sourceHyperlinks.Count &&
                    stories.CopiedSource(sourceHyperlinks[sourceIndex]);
                bool inserted = finding.TargetIndex is int targetIndex && targetIndex >= 0 && targetIndex < targetHyperlinkRoots.Count &&
                    stories.RewroteTarget(targetHyperlinkRoots[targetIndex]);
                bool written = finding.ChangeKind switch {
                    WordComparisonChangeKind.Deleted => deleted,
                    WordComparisonChangeKind.Inserted => inserted,
                    _ => deleted && inserted
                };
                if (written) tracked.Add(finding);
            }
        }

        private static OfficeXmlNode RootElement(OfficeXmlNode node) {
            while (node.Parent.Exists) node = node.Parent;
            return node;
        }

        /// <summary>
        /// Notes the findings the tracked-changes document has no revision for. Word's Compare doesn't add text to the
        /// compared document, so they stay in the comparison result only.
        /// </summary>
        private static void AddReportOnlyFindingsLimitation(WordComparisonResult result, HashSet<WordComparisonFinding> trackedHyperlinks, WordComparisonOptions options) {
            AddReportOnlyFindingsLimitation(result, result.Findings.Where(finding =>
                ShouldTrackFinding(finding, options) &&
                (IsReviewFinding(finding) ||
                 finding.Scope is WordComparisonScope.Field or WordComparisonScope.Bookmark or WordComparisonScope.List ||
                 finding.Scope == WordComparisonScope.Hyperlink && !trackedHyperlinks.Contains(finding))));
        }

        private static void AddReportOnlyFindingsLimitation(WordComparisonResult result, IEnumerable<WordComparisonFinding> findings) {
            List<WordComparisonFinding> reportOnly = findings.ToList();
            if (reportOnly.Count == 0) return;

            result.MergeLimitation(new WordComparisonLimitation(
                OfficeDiagnosticCodes.RedlineReportOnlyFindings,
                "Comment, revision, bookmark, list and field findings, and hyperlink changes that couldn't be tracked in place, are reported in the comparison result only; the tracked-changes document has no revisions or added text for them.",
                reportOnly.Any(finding => finding.ChangeKind != WordComparisonChangeKind.Inserted),
                reportOnly.Any(finding => finding.ChangeKind != WordComparisonChangeKind.Deleted)));
        }

        private static OfficeXmlNode TopLevelChild(OfficeXmlNode paragraph, OfficeXmlNode node) {
            while (node.Exists && node.Parent != paragraph) node = node.Parent;
            return node;
        }
    }
}
