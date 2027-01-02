using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        /// <summary>
        /// Tracks content control findings. <paramref name="targetOwnControls"/> holds the target's own controls, read before
        /// paragraphs were rewritten: deleted copies of source controls added since then aren't part of the target the
        /// comparison numbered, and a deleted control already copied with its paragraph isn't inserted again.
        /// </summary>
        private static void ApplyContentControlFindings(WordPackageView sourceDocument, WordPackageView targetDocument, WordComparisonResult result, WordComparisonOptions options,
            HashSet<OfficeXmlNode> targetOwnControls, Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph,
            List<(OfficeXmlNode Row, OfficeXmlNode Control, Action Insert)> rowControls) {
            List<RedlineContentControlEntry> sourceControls = GetRedlineContentControlEntries(sourceDocument);
            List<RedlineContentControlEntry> targetControls = GetRedlineContentControlEntries(targetDocument, targetOwnControls);
            List<OfficeXmlNode> copiedControls = GetRedlineContentControlEntries(targetDocument)
                .Select(entry => entry.ContentControl)
                .Where(control => !targetOwnControls.Contains(control))
                .ToList();
            HashSet<int> deletedSourceIndexes = GetDeletedContentControlRedlineSourceIndexes(result, options, sourceControls);
            HashSet<int> redlineTargetIndexes = GetContentControlRedlineTargetIndexes(result, options, targetControls);
            var rewrittenControls = new HashSet<int>();
            var appendedControls = new SortedDictionary<int, OfficeXmlNode>();
            HashSet<OfficeXmlNode> insertedTables = GetInsertedRedlineTables(GetRedlineTableEntries(targetDocument), result);

            // Changed controls come first: one that brings its own blocks back also restores the removed controls in them.
            foreach (WordComparisonFinding finding in result.Findings.OrderBy(finding => finding.ChangeKind == WordComparisonChangeKind.Modified ? 0 : 1)) {
                if (TryApplyDeletedContentControlFinding(finding, options, sourceControls, targetControls, deletedSourceIndexes, targetDocument, copiedControls, targetForSourceParagraph, rowControls, appendedControls)) {
                    continue;
                }

                if (!TryGetContentControlRedlineTargetIndex(finding, options, targetControls, out int targetIndex)) {
                    continue;
                }

                RedlineContentControlEntry entry = targetControls[targetIndex];
                if (rewrittenControls.Contains(targetIndex) ||
                    HasAncestorContentControlRedlineFinding(entry.ContentControl, targetControls, rewrittenControls)) {
                    continue;
                }

                if (HasDescendantContentControlRedlineFinding(entry.ContentControl, targetControls, redlineTargetIndexes) &&
                    HasUnchangedDirectContentControlText(finding, sourceControls, entry.ContentControl)) {
                    continue;
                }

                string? sourceText = GetContentControlRedlineText(sourceControls, finding.SourceIndex, finding.SourceText);
                string? targetText = GetContentControlRedlineText(targetControls, targetIndex, finding.TargetText);
                if (string.Equals(sourceText, targetText, StringComparison.Ordinal)) {
                    continue;
                }

                switch (finding.ChangeKind) {
                    case WordComparisonChangeKind.Modified:
                        SdtKind kind = GetSdtKind(entry.ContentControl);
                        OfficeXmlNode sourceContent = finding.SourceIndex is { } sourceIndex && sourceIndex >= 0 && sourceIndex < sourceControls.Count &&
                            kind is SdtKind.Run or SdtKind.Block && GetSdtKind(sourceControls[sourceIndex].ContentControl) == kind
                            ? sourceControls[sourceIndex].ContentControl.Child(W, "sdtContent") : default;
                        if (kind == SdtKind.Block) {
                            if (TryTrackControlBlocks(sourceContent, entry.ContentControl.Child(W, "sdtContent"), targetDocument, options)) {
                                RedlineStories.Active?.RevisedControls.Add(entry.ContentControl);
                                rewrittenControls.Add(targetIndex);
                                break;
                            }
                            sourceContent = default;
                        }
                        if (sourceContent.Exists) {
                            sourceText = TextWithItsSpaces(sourceContent, sourceText);
                            targetText = TextWithItsSpaces(entry.ContentControl.Child(W, "sdtContent"), targetText);
                        }
                        if (RewriteContentControlWithTrackedText(entry.ContentControl, sourceText, targetText, options)) {
                            if (sourceContent.Exists) CarryParagraphComments(sourceContent, entry.ContentControl.Child(W, "sdtContent"));
                            RedlineStories.Active?.RevisedControls.Add(entry.ContentControl);
                            rewrittenControls.Add(targetIndex);
                        }

                        break;
                    case WordComparisonChangeKind.Inserted:
                        if (TrackInsertedContentControl(entry.ContentControl, insertedTables, options)) {
                            RedlineStories.Active?.RevisedControls.Add(entry.ContentControl);
                            rewrittenControls.Add(targetIndex);
                        }

                        break;
                }
            }
        }

        /// <summary>The text of an inline control as written: findings compare it with its spaces collapsed.</summary>
        private static string? TextWithItsSpaces(OfficeXmlNode content, string? collapsed) {
            string text = string.Concat(DescendantsW(content, "t").Select(node => node.InnerText));
            return NormalizeFeatureText(text) == collapsed ? text : collapsed;
        }

        // The control pass owns the control's value, but not text outside it.
        private static void TrackRunsBesideControl(OfficeXmlNode source, OfficeXmlNode target, WordComparisonOptions options) {
            if (source.IsNone || ChildrenW(source, "sdt").Count != 1 || ChildrenW(target, "sdt").Count != 1) return;
            OfficeXmlNode control = target.Child(W, "sdt");
            List<OfficeXmlNode> children = source.Children().ToList();
            int split = children.IndexOf(source.Child(W, "sdt"));
            void InsertRemoved(IEnumerable<OfficeXmlNode> nodes, OfficeXmlNode before) {
                foreach (OfficeXmlNode copy in CreateDeletedCopies(nodes.Where(node => node.Is(W, "r")), source, target, options, options.RevisionDate ?? DateTimeOffset.UtcNow)) {
                    target.InsertBefore(copy, before);
                }
            }
            // A hyperlink or another inline wrapper can carry the surviving prefix or suffix.
            List<OfficeXmlNode> edited = target.Children().ToList();
            int editedSplit = edited.IndexOf(control);
            static bool HasRuns(OfficeXmlNode node) => node.Is(W, "r") || HasDescendant(node, W, "r");
            void TrackSide(IEnumerable<OfficeXmlNode> original, IEnumerable<OfficeXmlNode> replacement, OfficeXmlNode before) {
                var oldRuns = original.Where(HasRuns).ToList();
                var newRuns = replacement.Where(HasRuns).ToList();
                if (newRuns.Count == 0) {
                    InsertRemoved(oldRuns, before);
                    return;
                }
                if (!oldRuns.Concat(newRuns).All(run => run.Is(W, "r") &&
                    run.Children().ToList().All(child => child.Is(W, "rPr") || child.Is(W, "t")))) return;
                if (AreComparisonTextEqual(string.Concat(oldRuns.Select(run => GetRunText(run))),
                    string.Concat(newRuns.Select(run => GetRunText(run))), options)) return;
                // Keep removed runs against their control on either side.
                InsertRemoved(oldRuns, before);
                WrapUntrackedRuns(target, "ins", options, options.RevisionDate ?? DateTimeOffset.UtcNow, newRuns.Contains);
            }
            TrackSide(children.Take(split), edited.Take(editedSplit), control);
            TrackSide(children.Skip(split + 1), edited.Skip(editedSplit + 1), control.NextSibling);
        }

        private static bool TryApplyDeletedContentControlFinding(
            WordComparisonFinding finding,
            WordComparisonOptions options,
            IReadOnlyList<RedlineContentControlEntry> sourceControls,
            IReadOnlyList<RedlineContentControlEntry> targetControls,
            ISet<int> deletedSourceIndexes,
            WordPackageView targetDocument,
            List<OfficeXmlNode> copiedControls,
            Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph,
            List<(OfficeXmlNode Row, OfficeXmlNode Control, Action Insert)> rowControls,
            SortedDictionary<int, OfficeXmlNode> appendedControls) {
            if (!ShouldTrackFinding(finding, options) ||
                finding.Scope != WordComparisonScope.ContentControl ||
                finding.ChangeKind != WordComparisonChangeKind.Deleted ||
                !HasTrackedText(finding)) {
                return false;
            }

            int sourceIndex = finding.SourceIndex ?? -1;
            if (sourceIndex < 0 && !TryParseIndexedLocation(finding.Location, "content-control", out sourceIndex)) {
                return false;
            }

            if (sourceIndex < 0 || sourceIndex >= sourceControls.Count) {
                return false;
            }

            // Moving the paragraph or its enclosing table already restores the whole control.
            if (RedlineStories.Active?.Boxes.Restores(sourceControls[sourceIndex].ContentControl) == true) return true;
            if (RedlineStories.Active?.IsInReplacedControl(sourceControls[sourceIndex].ContentControl) == true) return true;
            if (HasAncestorContentControlRedlineFinding(sourceControls[sourceIndex].ContentControl, sourceControls, deletedSourceIndexes)) {
                return true;
            }

            // The paragraph rewrite already wrote this control as deleted content of its paragraph.
            int copied = copiedControls.FindIndex(copy => IsCopyOfContentControl(copy, sourceControls[sourceIndex].ContentControl));
            if (copied >= 0) {
                copiedControls.RemoveAt(copied);
                return true;
            }

            OfficeXmlNode deletedControl = sourceControls[sourceIndex].ContentControl.Clone(preserveMarkup: true);
            WordPackageView.CopyGridNormalizationState(sourceControls[sourceIndex].ContentControl, deletedControl);
            OfficeXmlNode binding = deletedControl.Child(W, "sdtPr").Child(W, "dataBinding");
            if (binding.Exists && !HasBindingStore(targetDocument.Main, binding)) binding.Remove();
            SdtKind deletedKind = GetSdtKind(sourceControls[sourceIndex].ContentControl);
            if (!RewriteContentControlWithTrackedText(deletedControl, deletedKind, GetContentControlRedlineText(sourceControls, sourceIndex, finding.SourceText), null, options)) {
                return false;
            }

            // A deleted row or table can bring its controls back with their original
            // cells. Wait for placement before adding a separate copy of the control.
            OfficeXmlNode row = AncestorW(sourceControls[sourceIndex].ContentControl, "tr");
            // With image tracking off the rebuilt row omits the drawing, even
            // when its text box contains a separately tracked control.
            bool omittedDrawing = !RedlineStories.TracksImages(options) && HasAncestorW(sourceControls[sourceIndex].ContentControl, "txbxContent");
            var control = sourceControls[sourceIndex].ContentControl;
            if (row.Exists && !omittedDrawing) rowControls.Add((row, control, Insert));
            else Insert();
            return true;

            void Insert() {
                OfficeXmlNode placed = InsertDeletedContentControl(targetDocument, sourceControls, targetControls, sourceIndex, deletedControl, deletedKind, targetForSourceParagraph, appendedControls);
                OfficeXmlNode sourceContent = sourceControls[sourceIndex].ContentControl.Child(W, "sdtContent");
                if (deletedKind == SdtKind.Block && placed.Is(W, "sdt") && sourceContent.Exists && RedlineStories.Active is { } stories) {
                    stories.DeferDeletedBlockControl(placed.Child(W, "sdtContent"), sourceContent, sourceControls[sourceIndex].LocationKind == WordFieldLocationKind.Body);
                }
            }
        }

        private static bool IsCopyOfContentControl(OfficeXmlNode copy, OfficeXmlNode source) {
            OfficeXmlNode copyProperties = copy.Child(W, "sdtPr");
            OfficeXmlNode sourceProperties = source.Child(W, "sdtPr");
            // Compare the runs, since pretty-printed controls have whitespace between elements
            // that changes when the runs are wrapped in a deletion.
            return ChildVal(copyProperties, "tag") == ChildVal(sourceProperties, "tag") &&
                   ChildVal(copyProperties, "alias") == ChildVal(sourceProperties, "alias") &&
                   string.Equals(string.Concat(DescendantsW(copy, "delText").Select(text => text.InnerText)),
                       string.Concat(DescendantsW(source, "t").Select(text => text.InnerText)), StringComparison.Ordinal);
        }

        /// <summary>The document's content controls in order; with <paramref name="include"/>, only those it holds.</summary>
        private static List<RedlineContentControlEntry> GetRedlineContentControlEntries(WordPackageView document, HashSet<OfficeXmlNode>? include = null) {
            WordPartView? mainPart = document.Main;
            if (mainPart == null) {
                return new List<RedlineContentControlEntry>();
            }

            var entries = new List<RedlineContentControlEntry>();
            foreach (WordFieldInventory.NodeFieldRoot root in WordFieldInventory.EnumerateFieldRoots(mainPart)) {
                foreach (OrderedElement ordered in EnumerateDescendantsWithOrder(root.Root, GetFeatureOrderBase(root.LocationKind))) {
                    if (ordered.Element.Is(W, "sdt") && (include == null || include.Contains(ordered.Element))) {
                        entries.Add(new RedlineContentControlEntry(
                            entries.Count,
                            root.PartUri,
                            root.LocationKind,
                            GetContentControlNoteId(ordered.Element),
                            ordered.Element));
                    }
                }
            }

            return entries;
        }

        private static Dictionary<OfficeXmlNode, OfficeXmlNode> RestoredControlParagraphs(WordPackageView source, WordPackageView target, WordComparisonResult result, WordComparisonOptions options) {
            var paragraphs = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
            if (!result.Findings.Any(f => f.Scope == WordComparisonScope.ContentControl)) return paragraphs;
            var controls = GetRedlineContentControlEntries(source);
            var indexes = GetDeletedContentControlRedlineSourceIndexes(result, options, controls);
            foreach (var finding in result.Findings) {
                if (finding.Scope == WordComparisonScope.ContentControl && finding.ChangeKind == WordComparisonChangeKind.Modified &&
                    finding.SourceIndex is int index && ShouldTrackFinding(finding, options) && HasChangedContentControlFindingText(finding)) indexes.Add(index);
            }
            foreach (int index in indexes) {
                var control = controls[index].ContentControl;
                if (GetSdtKind(control) != SdtKind.Block) continue;
                // A section can switch headers. Count a control only in the
                // story where its deleted copy will actually be placed.
                var container = controls[index].LocationKind == WordFieldLocationKind.Body
                    ? BodyOf(target.Main) : GetRedlineContentControlContainer(target, controls[index]);
                if (!container.Exists) continue;
                foreach (var paragraph in control.DescendantElements(W, "p")) {
                    if (!HasAncestorW(paragraph, "txbxContent")) paragraphs[paragraph] = container;
                }
            }
            return paragraphs;
        }

        private static HashSet<int> GetDeletedContentControlRedlineSourceIndexes(
            WordComparisonResult result,
            WordComparisonOptions options,
            IReadOnlyList<RedlineContentControlEntry> sourceControls) {
            var sourceIndexes = new HashSet<int>();

            foreach (WordComparisonFinding finding in result.Findings) {
                if (!ShouldTrackFinding(finding, options) ||
                    finding.Scope != WordComparisonScope.ContentControl ||
                    finding.ChangeKind != WordComparisonChangeKind.Deleted ||
                    !HasTrackedText(finding) ||
                    !HasChangedContentControlFindingText(finding)) {
                    continue;
                }

                int sourceIndex = finding.SourceIndex ?? -1;
                if (sourceIndex < 0 &&
                    !TryParseIndexedLocation(finding.Location, "content-control", out sourceIndex)) {
                    continue;
                }

                if (sourceIndex >= 0 && sourceIndex < sourceControls.Count) {
                    sourceIndexes.Add(sourceIndex);
                }
            }

            return sourceIndexes;
        }

        private static HashSet<int> GetContentControlRedlineTargetIndexes(
            WordComparisonResult result,
            WordComparisonOptions options,
            IReadOnlyList<RedlineContentControlEntry> targetControls) {
            var targetIndexes = new HashSet<int>();

            foreach (WordComparisonFinding finding in result.Findings) {
                if (TryGetContentControlRedlineTargetIndex(finding, options, targetControls, out int targetIndex) &&
                    HasChangedContentControlFindingText(finding)) {
                    targetIndexes.Add(targetIndex);
                }
            }

            return targetIndexes;
        }

        private static bool TryGetContentControlRedlineTargetIndex(
            WordComparisonFinding finding,
            WordComparisonOptions options,
            IReadOnlyList<RedlineContentControlEntry> targetControls,
            out int targetIndex) {
            targetIndex = finding.TargetIndex ?? -1;
            if (!ShouldTrackFinding(finding, options) ||
                finding.Scope != WordComparisonScope.ContentControl ||
                !HasTrackedText(finding)) {
                return false;
            }

            if (finding.ChangeKind != WordComparisonChangeKind.Modified &&
                finding.ChangeKind != WordComparisonChangeKind.Inserted) {
                return false;
            }

            if (targetIndex < 0 &&
                !TryParseIndexedLocation(finding.Location, "content-control", out targetIndex)) {
                return false;
            }

            return targetIndex >= 0 && targetIndex < targetControls.Count;
        }

        private static bool HasChangedContentControlFindingText(WordComparisonFinding finding) {
            string? sourceText = ExtractContentControlFindingText(finding.SourceText);
            string? targetText = ExtractContentControlFindingText(finding.TargetText);
            return !string.Equals(sourceText, targetText, StringComparison.Ordinal);
        }

        private static bool HasUnchangedDirectContentControlText(
            WordComparisonFinding finding,
            IReadOnlyList<RedlineContentControlEntry> sourceControls,
            OfficeXmlNode targetControl) {
            int sourceIndex = finding.SourceIndex ?? -1;
            if (sourceIndex < 0 &&
                !TryParseIndexedLocation(finding.Location, "content-control", out sourceIndex)) {
                return false;
            }

            if (sourceIndex < 0 || sourceIndex >= sourceControls.Count) {
                return false;
            }

            string sourceDirectText = GetDirectContentControlText(sourceControls[sourceIndex].ContentControl);
            string targetDirectText = GetDirectContentControlText(targetControl);
            return string.Equals(sourceDirectText, targetDirectText, StringComparison.Ordinal);
        }

        private static string GetDirectContentControlText(OfficeXmlNode contentControl) {
            return string.Concat(DescendantsW(contentControl, "t")
                .Where(text => !HasOtherContentControlAncestor(text, contentControl))
                .Select(text => text.InnerText));
        }

        private static bool HasOtherContentControlAncestor(OfficeXmlNode element, OfficeXmlNode contentControl) {
            for (OfficeXmlNode ancestor = element.Parent; !ancestor.IsNone; ancestor = ancestor.Parent) {
                if (ancestor.Is(W, "sdt") && ancestor != contentControl) {
                    return true;
                }
            }

            return false;
        }

        private static bool HasAncestorContentControlRedlineFinding(
            OfficeXmlNode contentControl,
            IReadOnlyList<RedlineContentControlEntry> contentControls,
            ISet<int> redlineIndexes) {
            if (redlineIndexes.Count == 0) {
                return false;
            }

            for (OfficeXmlNode ancestor = contentControl.Parent; !ancestor.IsNone; ancestor = ancestor.Parent) {
                if (!ancestor.Is(W, "sdt")) {
                    continue;
                }

                foreach (int redlineIndex in redlineIndexes) {
                    if (redlineIndex >= 0 &&
                        redlineIndex < contentControls.Count &&
                        contentControls[redlineIndex].ContentControl == ancestor) {
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool HasDescendantContentControlRedlineFinding(
            OfficeXmlNode contentControl,
            IReadOnlyList<RedlineContentControlEntry> targetControls,
            ISet<int> redlineTargetIndexes) {
            if (redlineTargetIndexes.Count == 0) {
                return false;
            }

            foreach (int targetIndex in redlineTargetIndexes) {
                OfficeXmlNode candidate = targetControls[targetIndex].ContentControl;
                if (candidate != contentControl && candidate.Parent.IsInside(contentControl) && !candidate.Parent.IsNone) {
                    return true;
                }
            }

            return false;
        }

        /// <summary>The level of a <c>w:sdt</c>, which depends on where it sits.</summary>
        private enum SdtKind {
            Block,
            Run,
            Cell,
            Row
        }

        private const string Word2010NamespaceUri = "http://schemas.microsoft.com/office/word/2010/wordml";

        /// <summary>A <c>w14:conflictIns</c> or <c>w14:conflictDel</c>, which holds run-level content.</summary>
        private static bool IsConflictRevision(OfficeXmlNode element) =>
            (string.Equals(element.LocalName, "conflictIns", StringComparison.Ordinal) ||
             string.Equals(element.LocalName, "conflictDel", StringComparison.Ordinal)) &&
            string.Equals(element.NamespaceUri, Word2010NamespaceUri, StringComparison.Ordinal);

        private static SdtKind GetSdtKind(OfficeXmlNode contentControl) {
            OfficeXmlNode parent = contentControl.Parent;
            for (int depth = 0; !parent.IsNone && depth < 256; depth++) {
                if (parent.NamespaceId != W) {
                    // A control in a Word 2010 conflict revision is a run-level control.
                    return IsConflictRevision(parent) ? SdtKind.Run : SdtKind.Block;
                }

                switch (parent.LocalName) {
                    case "sdtContent":
                        // The content of a control holds what the control itself holds.
                        parent = parent.Parent.Parent;
                        continue;
                    case "customXml":
                    case "smartTag":
                        parent = parent.Parent;
                        if (parent.Is(W, "p")) return SdtKind.Run;
                        continue;
                    case "p":
                    case "hyperlink":
                    case "fldSimple":
                    case "ins":
                    case "del":
                    case "moveFrom":
                    case "moveTo":
                    case "dir":
                    case "bdo":
                        return SdtKind.Run;
                    case "tr":
                        return SdtKind.Cell;
                    case "tbl":
                        return SdtKind.Row;
                    default:
                        return SdtKind.Block;
                }
            }

            return SdtKind.Block;
        }

        private static string GetSdtKindName(SdtKind kind) => kind switch {
            SdtKind.Run => "SdtRun",
            SdtKind.Cell => "SdtCell",
            SdtKind.Row => "SdtRow",
            _ => "SdtBlock"
        };

        /// <summary>
        /// Tracks a content control the edited document added as inserted where it stands, so its formatting, pictures,
        /// shapes and fields stay as they are rather than becoming plain text.
        /// </summary>
        /// <summary>The edited document's tables the comparison found no counterpart for in the original.</summary>
        private static HashSet<OfficeXmlNode> GetInsertedRedlineTables(IReadOnlyList<RedlineTableEntry> targetTables, WordComparisonResult result) {
            var inserted = new HashSet<OfficeXmlNode>();
            foreach (WordComparisonFinding finding in result.Findings) {
                if (finding.Scope == WordComparisonScope.Table && finding.ChangeKind == WordComparisonChangeKind.Inserted &&
                    TryParseTableLocation(finding.Location, out int index) && index >= 0 && index < targetTables.Count) {
                    inserted.Add(targetTables[index].Table);
                }
            }
            return inserted;
        }

        private static bool TrackInsertedContentControl(OfficeXmlNode contentControl, HashSet<OfficeXmlNode> insertedTables, WordComparisonOptions options) {
            OfficeXmlNode content = contentControl.Child(W, "sdtContent");
            if (content.IsNone) return false;

            DateTimeOffset date = options.RevisionDate ?? DateTimeOffset.UtcNow;
            // A simple field only tracks its result, so it becomes a complex field whose instruction is tracked with it.
            ExpandSimpleFields(content);
            // Rows of its new tables are marked inserted too, so rejecting removes those tables rather than leaving them
            // empty; a table the original already had stays.
            foreach (OfficeXmlNode row in content.DescendantElements(W, "tr")
                .Where(row => !HasRunAncestor(row, content) && insertedTables.Contains(TableOf(row))).ToList()) {
                MarkRowRevision(row, "ins", options);
            }
            // Paragraphs of the control itself; those in text boxes inside its pictures go with the run that holds them.
            List<OfficeXmlNode> paragraphs = content.DescendantElements(W, "p")
                .Where(paragraph => !HasRunAncestor(paragraph, content)).ToList();
            if (paragraphs.Count == 0) {
                WrapTrackedContent(content, "ins", options, date);
                TrackRemainingRuns(content, options, date);
                return true;
            }

            foreach (OfficeXmlNode paragraph in paragraphs) {
                WrapTrackedContent(paragraph, "ins", options, date);
                TrackParagraphMark(paragraph, "ins", options);
            }
            TrackRemainingRuns(content, options, date);
            return true;

            // Runs the wrapping leaves untracked that the image pass doesn't compare either, such as a shape or text
            // watermark without a picture, are tracked here so rejecting removes them with the rest of the control.
            // Pictures stay with the image pass, which also writes back a picture they replaced.
            static void TrackRemainingRuns(OfficeXmlNode content, WordComparisonOptions options, DateTimeOffset date) {
                foreach (OfficeXmlNode run in content.DescendantElements(W, "r").ToList()) {
                    if (HasRunAncestor(run, content) || IsInRevision(run, content) ||
                        run.DescendantElements(excludeUnknownContent: false).Any(IsRedlineImageElement)) {
                        continue;
                    }
                    OfficeXmlNode inserted = run.Parent.InsertBefore(run.CreateElement(W, "ins"), run);
                    SetRevisionAttributes(inserted, options.RevisionAuthor, date);
                    run.Remove();
                    inserted.Append(run);
                }
            }

            static OfficeXmlNode TableOf(OfficeXmlNode row) {
                OfficeXmlNode parent = row.Parent;
                while (parent.Exists && !parent.Is(W, "tbl")) parent = parent.Parent;
                return parent;
            }

            static bool HasRunAncestor(OfficeXmlNode node, OfficeXmlNode stop) {
                for (OfficeXmlNode parent = node.Parent; parent.Exists && parent != stop; parent = parent.Parent) {
                    if (parent.Is(W, "r")) return true;
                }
                return false;
            }
        }

        private static bool RewriteContentControlWithTrackedText(OfficeXmlNode contentControl, string? sourceText, string? targetText, WordComparisonOptions options) =>
            RewriteContentControlWithTrackedText(contentControl, GetSdtKind(contentControl), sourceText, targetText, options);

        private static bool RewriteContentControlWithTrackedText(OfficeXmlNode contentControl, SdtKind kind, string? sourceText, string? targetText, WordComparisonOptions options) {
            OfficeXmlNode content = contentControl.Child(W, "sdtContent");
            if (content.IsNone) {
                content = contentControl.InsertOrdered(contentControl.CreateElement(W, "sdtContent"), SdtOrder);
            }

            switch (kind) {
                case SdtKind.Run:
                    RemoveAllChildren(content);
                    AppendTrackedInlineContent(content, sourceText, targetText, options);
                    return true;
                case SdtKind.Block: {
                    RemoveAllChildren(content);
                    OfficeXmlNode paragraph = content.CreateElement(W, "p");
                    AppendTrackedInlineContent(paragraph, sourceText, targetText, options);
                    content.Append(paragraph);
                    return true;
                }
                case SdtKind.Cell: {
                    OfficeXmlNode templateCell = content.Child(W, "tc");
                    OfficeXmlNode trackedCell = CreateTrackedTableCell(content, templateCell, sourceText, targetText, options);
                    RemoveAllChildren(content);
                    content.Append(trackedCell);
                    return true;
                }
                case SdtKind.Row: {
                    OfficeXmlNode templateRow = content.Child(W, "tr");
                    OfficeXmlNode trackedRow = CreateTrackedTableRow(content, templateRow, sourceText, targetText, options);
                    RemoveAllChildren(content);
                    content.Append(trackedRow);
                    return true;
                }
                default:
                    return false;
            }
        }

        // w:sdt holds its properties, end properties and content in that order.
        private static readonly OfficeIMO.Core.Internal.OpenXml.OfficeXmlChildOrder SdtOrder = new(
            new[] { W, W, W },
            new[] { "sdtPr", "sdtEndPr", "sdtContent" },
            new[] { 0, 1, 2 });

        private static OfficeXmlNode CreateTrackedTableRow(OfficeXmlNode context, OfficeXmlNode templateRow, string? sourceText, string? targetText, WordComparisonOptions options) {
            OfficeXmlNode row = context.CreateElement(W, "tr");
            OfficeXmlNode rowProperties = templateRow.IsNone ? default : templateRow.Child(W, "trPr");
            if (!rowProperties.IsNone) {
                row.Append(rowProperties.Clone());
            }

            List<OfficeXmlNode> templateCells = templateRow.IsNone ? new List<OfficeXmlNode>() : ChildrenW(templateRow, "tc");
            if (templateCells.Count == 0) {
                row.Append(CreateTrackedTableCell(row, default, sourceText, targetText, options));
                return row;
            }

            for (int index = 0; index < templateCells.Count; index++) {
                OfficeXmlNode templateCell = templateCells[index];
                OfficeXmlNode cell = index == 0
                    ? CreateTrackedTableCell(row, templateCell, sourceText, targetText, options)
                    : templateCell.Clone();
                if (index != 0) WordPackageView.CopyGridNormalizationState(templateCell, cell);
                row.Append(cell);
            }

            return row;
        }

        private static OfficeXmlNode CreateTrackedTableCell(OfficeXmlNode context, OfficeXmlNode templateCell, string? sourceText, string? targetText, WordComparisonOptions options) {
            OfficeXmlNode cell = context.CreateElement(W, "tc");
            OfficeXmlNode cellProperties = templateCell.IsNone ? default : templateCell.Child(W, "tcPr");
            if (!cellProperties.IsNone) {
                cell.Append(cellProperties.Clone());
            }

            OfficeXmlNode paragraph = cell.CreateElement(W, "p");
            AppendTrackedInlineContent(paragraph, sourceText, targetText, options);
            cell.Append(paragraph);
            return cell;
        }

        private static void AppendTrackedInlineContent(OfficeXmlNode container, string? sourceText, string? targetText, WordComparisonOptions options) {
            if (!string.IsNullOrEmpty(sourceText)) {
                container.Append(CreateDeletedRun(container, sourceText!, options));
            }

            if (!string.IsNullOrEmpty(targetText)) {
                container.Append(CreateInsertedRun(container, targetText!, options));
            }

            if (container.FirstChild.IsNone) {
                container.Append(container.CreateElement(W, "r"));
            }
        }

        private static string? ExtractContentControlFindingText(string? displayText) {
            if (displayText == null) {
                return null;
            }

            const string textMarker = "; text=";
            int markerIndex = displayText.LastIndexOf(textMarker, StringComparison.Ordinal);
            if (markerIndex < 0) {
                return displayText;
            }

            return displayText.Substring(markerIndex + textMarker.Length);
        }

        private static string? GetContentControlRedlineText(IReadOnlyList<RedlineContentControlEntry> entries, int? index, string? fallbackDisplayText) {
            if (index.HasValue &&
                index.Value >= 0 &&
                index.Value < entries.Count) {
                return NormalizeFeatureText(InnerText(entries[index.Value].ContentControl));
            }

            return ExtractContentControlFindingText(fallbackDisplayText);
        }

        /// <summary>Places a deleted copy of a source control and returns the block that went in, or nothing.</summary>
        private static OfficeXmlNode InsertDeletedContentControl(
            WordPackageView targetDocument,
            IReadOnlyList<RedlineContentControlEntry> sourceControls,
            IReadOnlyList<RedlineContentControlEntry> targetControls,
            int sourceIndex,
            OfficeXmlNode deletedControl,
            SdtKind deletedKind,
            Func<OfficeXmlNode, OfficeXmlNode> targetForSourceParagraph,
            SortedDictionary<int, OfficeXmlNode> appendedControls) {
            RedlineContentControlEntry entry = sourceControls[sourceIndex];
            if (deletedKind == SdtKind.Block) {
                // The control goes before the first later paragraph the redline has a place for, or a later control it still has.
                int later = sourceIndex + 1;
                for (OfficeXmlNode next = entry.ContentControl.NextSibling; next.Exists; next = next.NextSibling) {
                    if (next.Is(W, "sdt")) {
                        // The controls are in document order, so each search goes on after the last one.
                        int found = later;
                        while (found < sourceControls.Count && sourceControls[found].ContentControl != next) found++;
                        if (found == sourceControls.Count) continue;
                        later = found + 1;
                        if (FindMatchingTargetContentControl(sourceControls[found], targetControls, entry) != null) break;
                    }
                    if (!next.Is(W, "p")) continue;
                    OfficeXmlNode anchor = RestorationAnchor(targetForSourceParagraph(next), block: true);
                    if (anchor.Exists && anchor.IsAttached && BlockContainer(anchor) is { } container &&
                        (container.Is(W, "body") || container.Is(W, "hdr") || container.Is(W, "ftr"))) {
                        return InsertRedlineCopy(container, deletedControl, TopLevelChild(container, anchor));
                    }
                }
            }
            if (TryInsertDeletedContentControlAtTargetGap(sourceControls, targetControls, sourceIndex, deletedControl, deletedKind, out OfficeXmlNode placed)) {
                return placed;
            }

            OfficeXmlNode targetContainer = GetRedlineContentControlContainer(targetDocument, entry);
            if (targetContainer.IsNone) {
                return default;
            }

            OfficeXmlNode block = CreateDeletedContentControlRedlineBlock(targetContainer, deletedControl, deletedKind);
            // A row control can arrive after a later body control. Order only
            // the copies without a surviving anchor, within their own story.
            OfficeXmlNode nextCopy = appendedControls.FirstOrDefault(pair =>
                pair.Key > sourceIndex && pair.Value.Parent == targetContainer).Value;
            return appendedControls[sourceIndex] = nextCopy.Exists
                ? InsertRedlineCopy(targetContainer, block, nextCopy)
                : InsertContentControlRedlineElement(targetContainer, block);
        }

        /// <summary>A block that can hold a deleted control where blocks go: the control itself, or a paragraph or table around it.</summary>
        private static OfficeXmlNode CreateDeletedContentControlRedlineBlock(OfficeXmlNode context, OfficeXmlNode deletedControl, SdtKind kind) {
            switch (kind) {
                case SdtKind.Block:
                    return deletedControl;
                case SdtKind.Run: {
                    OfficeXmlNode paragraph = context.CreateElement(W, "p");
                    InsertRedlineCopy(paragraph, deletedControl);
                    return paragraph;
                }
                case SdtKind.Cell: {
                    OfficeXmlNode table = context.CreateElement(W, "tbl");
                    OfficeXmlNode row = table.CreateElement(W, "tr");
                    InsertRedlineCopy(row, deletedControl);
                    table.Append(row);
                    return table;
                }
                case SdtKind.Row: {
                    OfficeXmlNode table = context.CreateElement(W, "tbl");
                    InsertRedlineCopy(table, deletedControl);
                    return table;
                }
                default:
                    return context.CreateElement(W, "p");
            }
        }

        /// <summary>How a block made by <see cref="CreateDeletedContentControlRedlineBlock"/> or a deleted control reads where it is inserted.</summary>
        private enum RedlineBlockKind {
            Paragraph,
            Table,
            BlockControl,
            RunControl,
            Other
        }

        private static bool TryInsertDeletedContentControlAtTargetGap(
            IReadOnlyList<RedlineContentControlEntry> sourceControls,
            IReadOnlyList<RedlineContentControlEntry> targetControls,
            int sourceIndex,
            OfficeXmlNode deletedControl,
            SdtKind deletedKind,
            out OfficeXmlNode placed) {
            placed = default;
            if (sourceIndex < 0 || sourceIndex >= sourceControls.Count || targetControls.Count == 0) {
                return false;
            }

            RedlineContentControlEntry sourceEntry = sourceControls[sourceIndex];
            for (int index = sourceIndex + 1; index < sourceControls.Count; index++) {
                RedlineContentControlEntry? targetEntry = FindMatchingTargetContentControl(sourceControls[index], targetControls, sourceEntry);
                if (TryInsertDeletedContentControlNearTarget(targetEntry, deletedControl, deletedKind, beforeTarget: true, out placed)) {
                    return true;
                }
            }

            for (int index = sourceIndex - 1; index >= 0; index--) {
                RedlineContentControlEntry? targetEntry = FindMatchingTargetContentControl(sourceControls[index], targetControls, sourceEntry);
                if (TryInsertDeletedContentControlNearTarget(targetEntry, deletedControl, deletedKind, beforeTarget: false, out placed)) {
                    return true;
                }
            }

            return false;
        }

        private static bool TryInsertDeletedContentControlNearTarget(RedlineContentControlEntry? targetEntry, OfficeXmlNode deletedControl, SdtKind deletedKind, bool beforeTarget, out OfficeXmlNode placed) {
            placed = default;
            if (targetEntry == null || targetEntry.ContentControl.Parent.IsNone) {
                return false;
            }

            RedlineBlockKind controlKind = deletedKind switch {
                SdtKind.Block => RedlineBlockKind.BlockControl,
                SdtKind.Run => RedlineBlockKind.RunControl,
                _ => RedlineBlockKind.Other
            };
            if (CanInsertContentControlGapBlockBeside(targetEntry.ContentControl, controlKind)) {
                placed = InsertRedlineCopy(targetEntry.ContentControl.Parent, deletedControl,
                    beforeTarget ? targetEntry.ContentControl : targetEntry.ContentControl.NextSibling);

                return true;
            }

            RedlineBlockKind blockKind = deletedKind switch {
                SdtKind.Block => RedlineBlockKind.BlockControl,
                SdtKind.Run => RedlineBlockKind.Paragraph,
                SdtKind.Cell => RedlineBlockKind.Table,
                SdtKind.Row => RedlineBlockKind.Table,
                _ => RedlineBlockKind.Paragraph
            };
            OfficeXmlNode anchor = GetContentControlGapAnchor(targetEntry.ContentControl, blockKind);
            if (anchor.IsNone || anchor.Parent.IsNone) {
                return false;
            }

            OfficeXmlNode block = CreateDeletedContentControlRedlineBlock(anchor.Parent, deletedControl, deletedKind);
            placed = InsertRedlineCopy(anchor.Parent, block, beforeTarget ? anchor : anchor.NextSibling);

            return true;
        }

        private static OfficeXmlNode GetContentControlGapAnchor(OfficeXmlNode targetControl, RedlineBlockKind block) {
            if (CanInsertContentControlGapBlockBeside(targetControl, block)) {
                return targetControl;
            }

            OfficeXmlNode paragraph = AncestorW(targetControl, "p");
            if (!paragraph.IsNone && CanInsertContentControlGapBlockBeside(paragraph, block)) {
                return paragraph;
            }

            OfficeXmlNode table = AncestorW(targetControl, "tbl");
            if (!table.IsNone && CanInsertContentControlGapBlockBeside(table, block)) {
                return table;
            }

            return default;
        }

        private static bool CanInsertContentControlGapBlockBeside(OfficeXmlNode anchor, RedlineBlockKind block) {
            OfficeXmlNode parent = anchor.Parent;
            if (parent.NamespaceId != W) {
                return false;
            }

            switch (parent.LocalName) {
                case "body":
                case "hdr":
                case "ftr":
                case "footnote":
                case "endnote":
                case "tc":
                    return block is RedlineBlockKind.Paragraph or RedlineBlockKind.Table or RedlineBlockKind.BlockControl;
                case "sdtContent":
                    // The content of a block control holds blocks; the content of a run control holds runs.
                    SdtKind owner = parent.Parent.Is(W, "sdt") ? GetSdtKind(parent.Parent) : SdtKind.Block;
                    if (owner == SdtKind.Block) return block is RedlineBlockKind.Paragraph or RedlineBlockKind.Table or RedlineBlockKind.BlockControl;
                    if (owner == SdtKind.Run) return block is RedlineBlockKind.RunControl;
                    return false;
                case "p":
                    return block is RedlineBlockKind.RunControl;
                default:
                    return false;
            }
        }

        private static RedlineContentControlEntry? FindMatchingTargetContentControl(
            RedlineContentControlEntry sourceCandidate,
            IReadOnlyList<RedlineContentControlEntry> targetControls,
            RedlineContentControlEntry deletedSourceEntry) {
            string sourceKey = GetContentControlPlacementKey(sourceCandidate.ContentControl);
            if (string.IsNullOrEmpty(sourceKey)) {
                return null;
            }

            return targetControls.FirstOrDefault(target =>
                string.Equals(target.PartUri, deletedSourceEntry.PartUri, StringComparison.Ordinal) &&
                target.LocationKind == deletedSourceEntry.LocationKind &&
                string.Equals(target.NoteId, deletedSourceEntry.NoteId, StringComparison.Ordinal) &&
                string.Equals(GetContentControlPlacementKey(target.ContentControl), sourceKey, StringComparison.Ordinal) &&
                RestorationAnchor(target.ContentControl).Exists);
        }

        private static string GetContentControlPlacementKey(OfficeXmlNode contentControl) {
            OfficeXmlNode properties = contentControl.Child(W, "sdtPr");
            string alias = ChildVal(properties, "alias") ?? string.Empty;
            string tag = ChildVal(properties, "tag") ?? string.Empty;
            OfficeXmlNode dataBinding = properties.IsNone ? default : properties.Child(W, "dataBinding");
            string binding = dataBinding.IsNone
                ? string.Empty
                : string.Join("|", dataBinding.Attribute(W, "storeItemID") ?? string.Empty, dataBinding.Attribute(W, "xpath") ?? string.Empty, dataBinding.Attribute(W, "prefixMappings") ?? string.Empty);

            string typeName = GetSdtKindName(GetSdtKind(contentControl));
            if (!string.IsNullOrWhiteSpace(alias) ||
                !string.IsNullOrWhiteSpace(tag) ||
                !string.IsNullOrWhiteSpace(binding)) {
                return string.Join("|", typeName, alias, tag, binding);
            }

            return typeName + "|" + NormalizeFeatureText(InnerText(contentControl));
        }

        private static OfficeXmlNode GetRedlineContentControlContainer(WordPackageView targetDocument, RedlineContentControlEntry entry) {
            WordPartView? mainPart = targetDocument.Main;
            if (mainPart == null) {
                return default;
            }

            // The two documents can keep the same header or footer in parts of different names.
            if (entry.LocationKind is WordFieldLocationKind.Header or WordFieldLocationKind.Footer) {
                return RedlineStories.Active?.PairedRunningStory(RootElement(entry.ContentControl)) ?? default;
            }

            foreach (WordFieldInventory.NodeFieldRoot root in WordFieldInventory.EnumerateFieldRoots(mainPart)) {
                if (!string.Equals(root.PartUri, entry.PartUri, StringComparison.Ordinal)) {
                    continue;
                }

                if (entry.LocationKind == WordFieldLocationKind.Footnote) {
                    return FindNoteContainer(root.Root, "footnote", entry.NoteId);
                }

                if (entry.LocationKind == WordFieldLocationKind.Endnote) {
                    return FindNoteContainer(root.Root, "endnote", entry.NoteId);
                }

                return root.Root;
            }

            // A control of a header, footer or note the redline doesn't have stays out: the story pass decides which of
            // those the redline keeps, and the body is no place for them.
            return entry.LocationKind == WordFieldLocationKind.Body ? BodyOf(mainPart) : default;
        }

        private static OfficeXmlNode FindNoteContainer(OfficeXmlNode root, string noteName, string? noteId) {
            if (string.IsNullOrWhiteSpace(noteId)) {
                return default;
            }

            foreach (OfficeXmlNode note in root.Children(W, noteName)) {
                if (string.Equals(note.Attribute(W, "id"), noteId, StringComparison.Ordinal)) {
                    return note;
                }
            }

            return default;
        }

        private static string? GetContentControlNoteId(OfficeXmlNode contentControl) {
            OfficeXmlNode footnote = AncestorW(contentControl, "footnote");
            long? footnoteId = footnote.IsNone ? null : GetNoteId(footnote);
            if (footnoteId != null) {
                return footnoteId.Value.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }

            OfficeXmlNode endnote = AncestorW(contentControl, "endnote");
            return endnote.IsNone ? null : GetNoteId(endnote)?.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        private static OfficeXmlNode InsertContentControlRedlineElement(OfficeXmlNode container, OfficeXmlNode element) {
            if (container.Is(W, "body")) {
                OfficeXmlNode sectionProperties = container.Children(W, "sectPr").Last();
                if (!sectionProperties.IsNone) {
                    return InsertRedlineCopy(container, element, sectionProperties);
                }
            }

            return InsertRedlineCopy(container, element);
        }

        private static bool TryParseIndexedLocation(string location, string prefix, out int index) {
            index = -1;
            string start = prefix + "[";
            if (!location.StartsWith(start, StringComparison.Ordinal) ||
                !location.EndsWith("]", StringComparison.Ordinal)) {
                return false;
            }

            string indexText = location.Substring(start.Length, location.Length - start.Length - 1);
            return int.TryParse(indexText, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out index);
        }

        private sealed class RedlineContentControlEntry {
            internal RedlineContentControlEntry(int index, string partUri, WordFieldLocationKind locationKind, string? noteId, OfficeXmlNode contentControl) {
                Index = index;
                PartUri = partUri;
                LocationKind = locationKind;
                NoteId = noteId;
                ContentControl = contentControl;
            }

            internal int Index { get; }

            internal string PartUri { get; }

            internal WordFieldLocationKind LocationKind { get; }

            internal string? NoteId { get; }

            internal OfficeXmlNode ContentControl { get; }
        }
    }
}
