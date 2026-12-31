using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Drawings without a picture: lines, boxes, text boxes, charts, diagrams and horizontal rules. The paragraph and image passes track text and
    // pictures, so this one runs last and compares what the redline shows once every change is rejected with the source.
    public static partial class WordDocumentComparer {
        /// <summary>
        /// Tracks the body's shapes as Word's compare does: one only the target has is inserted, and one only the source
        /// has is a deleted copy in the paragraph that stands for the one it was in.
        /// </summary>
        private static void TrackBodyShapes(WordPackageView source, WordPackageView target, WordComparisonOptions options,
            HashSet<OfficeXmlNode> targetOwnRemovals, Dictionary<OfficeXmlNode, OfficeXmlNode> deletedParagraphCopies,
            Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph) {
            if (!TracksShapes(options) || source.Main is not { } sourceMain || target.Main is not { } targetMain) return;
            TrackShapes(sourceMain, BodyOf(sourceMain), new RedlineImageContainer(0, BodyPartKey, targetMain, BodyOf(targetMain), BodyPartOrderBase),
                target, options, targetOwnRemovals, deletedParagraphCopies, targetForSourceParagraph);
        }

        /// <summary>Tracks shapes as <see cref="TrackBodyShapes"/> does in each header and footer the comparison paired.</summary>
        private static void TrackStoryShapes(WordPackageView target, WordComparisonOptions options,
            HashSet<OfficeXmlNode> targetOwnRemovals, Dictionary<OfficeXmlNode, OfficeXmlNode> deletedParagraphCopies,
            Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph, RedlineStories stories) {
            if (!TracksShapes(options)) return;
            foreach ((string key, WordPartView sourcePart, OfficeXmlNode sourceRoot, WordPartView targetPart, OfficeXmlNode targetRoot) in stories.PairedRunningStories()) {
                TrackShapes(sourcePart, sourceRoot, new RedlineImageContainer(0, key, targetPart, targetRoot, HeaderPartOrderBase),
                    target, options, targetOwnRemovals, deletedParagraphCopies, targetForSourceParagraph);
            }
        }

        private static void TrackShapes(WordPartView sourcePart, OfficeXmlNode sourceRoot, RedlineImageContainer container, WordPackageView target,
            WordComparisonOptions options, HashSet<OfficeXmlNode> targetOwnRemovals, Dictionary<OfficeXmlNode, OfficeXmlNode> deletedParagraphCopies,
            Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph) {
            List<OfficeXmlNode> originals = GetRedlineShapes(sourceRoot);
            List<OfficeXmlNode> rejected = GetRedlineShapes(container.Container)
                .Where(shape => RedlineImageEntry.SurvivesRejection(shape) && !IsInOwnRemoval(shape)).ToList();
            if (originals.Count == 0 && rejected.Count == 0) return;

            var kept = new HashSet<OfficeXmlNode>();
            var restored = new HashSet<OfficeXmlNode>();
            // Boxes of one size and style differ only in their text, so those with the same text are paired first.
            Pair(shape => GetShapeSignature(shape) + "\n" + OriginalText(shape));
            Pair(GetShapeSignature);
            DateTimeOffset date = options.RevisionDate ?? DateTimeOffset.UtcNow;
            foreach (OfficeXmlNode shape in rejected) {
                // Text the target's box shares with the source's isn't inserted, so neither is the box around it.
                if (kept.Contains(shape) || IsInRevision(shape.Parent, default) ||
                    shape.DescendantElements(W, "txbxContent").Any(box => box.DescendantElements(W, "r").Any(run => HasVisibleContent(run) && AncestorW(run, "ins").IsNone))) {
                    continue;
                }
                OfficeXmlNode run = IsolateDrawingRun(shape.Parent, shape);
                OfficeXmlNode inserted = run.Parent.InsertBefore(run.CreateElement(W, "ins"), run);
                SetRevisionAttributes(inserted, options.RevisionAuthor, date);
                run.Tree!.MoveWithLeadingMarkup(run.Node, inserted.Node, OfficeXmlTree.NoNode);
            }

            var placed = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            foreach (OfficeXmlNode shape in originals) {
                OfficeXmlNode refilled = RefilledParagraph(AncestorW(shape, "p"), out bool inRemovedControl);
                if (restored.Contains(shape) || !TryGetBoxCopies(shape, inRemovedControl, deletedParagraphCopies, targetForSourceParagraph, out List<OfficeXmlNode> boxCopies)) continue;
                var entry = new RedlineImageEntry(0, 0, container.PartKey, 0, sourcePart, sourceRoot, shape.Parent, shape);
                OfficeXmlNode run = CloneImageRunForPart(container.Container, entry, container.Part, target);
                if (run.IsNone) continue;
                // Without a paragraph of its own in the redline, the box stands where its text was.
                OfficeXmlNode paragraph = inRemovedControl ? refilled : targetForSourceParagraph(AncestorW(shape, "p"));
                foreach (OfficeXmlNode marker in run.DescendantElements(excludeUnknownContent: false).Where(IsBoxMarker).ToList()) marker.Remove();
                // The box brings its blank lines back, so body paragraphs that were matched with them are new.
                foreach (OfficeXmlNode inner in inRemovedControl ? Enumerable.Empty<OfficeXmlNode>() : shape.DescendantElements(W, "txbxContent").SelectMany(box => box.DescendantElements(W, "p"))) {
                    string blank = GetParagraphText(inner);
                    if (blank.Length != 0 && !deletedParagraphCopies.ContainsKey(inner) && targetForSourceParagraph(inner) is { Exists: true, IsAttached: true } match &&
                        IsBodySibling(match) && match.Child(W, "ins").IsNone) TrackInsertedParagraph(match, blank, options);
                }
                OfficeXmlNode deleted = WrapRunAsDeleted(container.Container, run, options);
                if (boxCopies.Count > 0 && !paragraph.Exists && !inRemovedControl &&
                    TryInsertInOwnDeletedParagraph(target, entry, deleted, targetForSourceParagraph, deletedParagraphCopies, options)) {
                    foreach (OfficeXmlNode copy in boxCopies) RemoveBoxCopy(copy);
                    continue;
                }
                if (boxCopies.Count > 0 && !paragraph.Exists) {
                    paragraph = boxCopies[0];
                    ClearBoxCopy(paragraph);
                    if (paragraph.LastChild is var stayed && HoldsDrawing(stayed)) placed[paragraph] = stayed;
                    boxCopies.RemoveAt(0);
                    // It stands for the paragraph the box was in, not for the one inside the box.
                    foreach (OfficeXmlNode property in paragraph.Child(W, "pPr").Children().ToList()) {
                        if (!property.Is(W, "rPr")) property.Remove();
                    }
                    CopyDeletedParagraphProperties(target, paragraph, AncestorW(shape, "p"));
                    deletedParagraphCopies[AncestorW(shape, "p")] = paragraph;
                }
                foreach (OfficeXmlNode copy in boxCopies) RemoveBoxCopy(copy);
                if (!paragraph.Exists || !RedlineImageEntry.SurvivesRejection(paragraph) || IsInTextOnlyContentControl(paragraph)) {
                    if (!TryInsertInOwnDeletedParagraph(target, entry, deleted, targetForSourceParagraph, deletedParagraphCopies, options)) {
                        TryInsertDeletedImageAtSourceParagraphGap(entry, container, deleted, placed, options);
                    }
                } else if (HasTextBeforeImage(entry)) {
                    paragraph.Append(deleted);
                } else if (placed.TryGetValue(paragraph, out OfficeXmlNode previous) && previous.IsAttached) {
                    placed[paragraph] = previous.InsertAfterSelf(deleted);
                } else {
                    placed[paragraph] = paragraph.InsertBefore(deleted, paragraph.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr")));
                }
            }

            void Pair(Func<OfficeXmlNode, string> signature) {
                List<OfficeXmlNode> before = originals.Where(shape => !restored.Contains(shape)).ToList(), after = rejected.Where(shape => !kept.Contains(shape)).ToList();
                if (before.Count == 0 || after.Count == 0) return;
                foreach (MatchedIndexPair match in FindMatchingIndexes(before.Select(signature).ToList(), after.Select(signature).ToList(), StringComparer.Ordinal)) {
                    restored.Add(before[match.SourceIndex]);
                    kept.Add(after[match.TargetIndex]);
                }
            }

            static string OriginalText(OfficeXmlNode shape) => string.Concat(ShapeOf(shape).DescendantElements()
                .Where(node => (node.Is(W, "t") || node.Is(W, "delText")) && AncestorW(node, "ins").IsNone).Select(node => node.InnerText));

            bool IsInOwnRemoval(OfficeXmlNode node) {
                for (; node.Exists; node = node.Parent) {
                    if (targetOwnRemovals.Contains(node)) return true;
                }
                return false;
            }
        }

        /// <summary>
        /// The deleted body copies the paragraph pass made of a removed box's text, which the box's own copy replaces.
        /// False when part of the box lives on elsewhere, so the box can't come back as a whole. Nothing else brings back the
        /// controls in a box of a removed control.
        /// </summary>
        private static bool TryGetBoxCopies(OfficeXmlNode shape, bool inRemovedControl,
            Dictionary<OfficeXmlNode, OfficeXmlNode> deletedParagraphCopies, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph, out List<OfficeXmlNode> copies) {
            copies = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode box in shape.DescendantElements(W, "txbxContent")) {
                if (box.DescendantElements(W, "tbl").Any() || !inRemovedControl && box.DescendantElements(W, "sdt").Any()) return false;
                foreach (OfficeXmlNode paragraph in box.DescendantElements(W, "p")) {
                    if (deletedParagraphCopies.TryGetValue(paragraph, out OfficeXmlNode copy)) {
                        if (inRemovedControl && !copy.IsAttached) continue;
                        if (!copy.IsAttached || HasAncestorW(copy, "txbxContent") || HasPictures(copy) || HasDescendant(copy, W, "ins")) return false;
                        copies.Add(copy);
                    } else if (!string.IsNullOrWhiteSpace(GetParagraphText(paragraph)) && !InFallback(paragraph) &&
                        (!inRemovedControl || targetForSourceParagraph(paragraph).Exists)) {
                        return false;
                    }
                }
            }
            return true;

            static bool InFallback(OfficeXmlNode node) {
                for (node = node.Parent; node.Exists; node = node.Parent) {
                    if (node.Is(Mc, "Fallback")) return true;
                }
                return false;
            }
        }

        /// <summary>The paragraph that stands for a source paragraph in the restored content of a removed block control.</summary>
        private static OfficeXmlNode RefilledParagraph(OfficeXmlNode paragraph, out bool inRemovedControl) {
            inRemovedControl = false;
            if (RedlineStories.Active is not { } stories) return default;
            for (OfficeXmlNode ancestor = paragraph.Parent; ancestor.Exists; ancestor = ancestor.Parent) {
                if (!stories.RefilledControls.TryGetValue(ancestor, out OfficeXmlNode content) || !content.IsAttached) continue;
                inRemovedControl = true;
                List<OfficeXmlNode> originals = Paragraphs(ancestor), copies = Paragraphs(content);
                return originals.Count == copies.Count ? copies[originals.IndexOf(paragraph)] : default;
            }
            return default;

            static List<OfficeXmlNode> Paragraphs(OfficeXmlNode root) =>
                root.DescendantElements(W, "p").Where(paragraph => !HasAncestorW(paragraph, "txbxContent")).ToList();
        }

        private static void RemoveBoxCopy(OfficeXmlNode copy) {
            if (ChildrenW(copy.Parent, "p").Count > 1 && !HoldsDrawing(copy)) {
                copy.Remove();
            } else {
                ClearBoxCopy(copy);
            }
        }

        private static bool HoldsDrawing(OfficeXmlNode node) => node.DescendantElements(excludeUnknownContent: false)
            .Any(static element => element.NamespaceId == W && PictureRunContent.Contains(element.LocalName));

        // An object placed there since the copy was made stays.
        private static void ClearBoxCopy(OfficeXmlNode copy) {
            foreach (OfficeXmlNode child in copy.Children().ToList()) {
                if (!child.Is(W, "pPr") && !HoldsDrawing(child)) child.Remove();
            }
        }

        // The source's comments and bookmarks aren't the target's, whose ids these would clash with.
        private static bool IsBoxMarker(OfficeXmlNode node) => node.NamespaceId == W &&
            node.LocalName is "commentRangeStart" or "commentRangeEnd" or "commentReference" or "bookmarkStart" or "bookmarkEnd";

        private static bool TracksShapes(WordComparisonOptions options) =>
            options.CompareShapes && RedlineStories.TracksImages(options) && RedlineStories.IncludesScope(options, WordComparisonScope.Shape);

        /// <summary>The run content that holds each shape without a picture, in order; shapes inside a text box go with their box.</summary>
        private static List<OfficeXmlNode> GetRedlineShapes(OfficeXmlNode body) {
            var shapes = new List<OfficeXmlNode>();
            if (body.IsNone) return shapes;
            foreach (OfficeXmlNode content in body.DescendantElements(excludeUnknownContent: false)) {
                if (!content.Parent.Is(W, "r") || !(content.Is(W, "drawing") || content.Is(W, "pict") || content.Is(Mc, "AlternateContent")) ||
                    HasAncestorW(content, "txbxContent") ||
                    ShapeOf(content) is not { Exists: true } shape ||
                    // The picture pass reads the same branch: a shape can have a picture only in its fallback.
                    (content.Is(Mc, "AlternateContent") && WordAlternateContentResolver.SelectBranch(content) is { Exists: true } branch ? branch : shape).DescendantElements(excludeUnknownContent: false).Any(static node => node.Is(Dml, "blip") || node.Is(Vml, "imagedata"))) {
                    continue;
                }
                shapes.Add(content);
            }
            return shapes;
        }

        /// <summary>The shape Word shows for run content: a horizontal rule or other legacy shape, or a drawing of the first branch.</summary>
        private static OfficeXmlNode ShapeOf(OfficeXmlNode content) {
            if (content.Is(W, "pict")) return content;
            return content.Is(W, "drawing") ? content : FirstDescendant(content, W, "drawing");
        }

        private static string GetShapeSignature(OfficeXmlNode content) => GetElementSignature(ShapeOf(content), ShapeSignatureRules.Instance);

        /// <summary>A shape's markup without its text and without the names and ids Word gives a shape again when it saves.</summary>
        private sealed class ShapeSignatureRules : SignatureRules {
            internal static readonly ShapeSignatureRules Instance = new();

            internal override bool Skip(OfficeXmlNode element) => element.Is(W, "txbxContent");

            internal override void Rewrite(OfficeXmlNode element, List<WordXmlAttribute> attributes) =>
                RemoveAll(attributes, static attribute => attribute.NamespaceUri == OfficeRelationshipNamespace ||
                    attribute.LocalName is "id" or "name" or "spid" or "anchorId" or "editId" or "relativeHeight" or "gfxdata");
        }
    }
}
