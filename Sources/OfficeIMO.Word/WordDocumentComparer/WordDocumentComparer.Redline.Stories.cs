using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Stories the tracked-changes document needs beyond the ones the comparison paired, as Word's Compare writes them:
    // a source header, footer or note the target has none for goes in as deleted content in a story of its own, and a
    // header or footer part the comparison read once, because another section has one just like it, gets the same
    // revisions in every section.
    public static partial class WordDocumentComparer {
        private static readonly string[] HeaderFooterTypes = { "default", "first", "even" };

        private sealed class RunningStoryKind {
            internal static readonly RunningStoryKind Header = new("headerReference", "header", "hdr", HeaderPartKeyPrefix,
                WordPackageView.HeaderRelationshipType, WordPackageView.HeaderContentType);

            internal static readonly RunningStoryKind Footer = new("footerReference", "footer", "ftr", FooterPartKeyPrefix,
                WordPackageView.FooterRelationshipType, WordPackageView.FooterContentType);

            private RunningStoryKind(string referenceName, string name, string rootName, string keyPrefix, string relationshipType, string contentType) {
                ReferenceName = referenceName;
                Name = name;
                RootName = rootName;
                KeyPrefix = keyPrefix;
                RelationshipType = relationshipType;
                ContentType = contentType;
            }

            internal string ReferenceName { get; }
            internal string Name { get; }
            internal string RootName { get; }
            internal string KeyPrefix { get; }
            internal string RelationshipType { get; }
            internal string ContentType { get; }
        }

        /// <summary>The comparison keys of a document's headers or footers, read before the redline changes them.</summary>
        private sealed class RunningStoryKeys {
            internal RunningStoryKeys(WordPartView? mainPart, RunningStoryKind kind) {
                if (mainPart == null) return;
                var twins = new Dictionary<WordPartView, WordPartView>();
                foreach (KeyValuePair<WordPartView, string> keyed in CreateOrderedHeaderFooterPartKeys(mainPart, kind.ReferenceName, kind.RelationshipType, kind.RootName, kind.KeyPrefix, twins)) {
                    KeyOf[keyed.Key] = keyed.Value;
                    KeyedParts[keyed.Value] = keyed.Key;
                }

                foreach (KeyValuePair<WordPartView, WordPartView> twin in twins) {
                    KeyOf[twin.Key] = KeyOf[twin.Value];
                    Twins[twin.Key] = twin.Value;
                }
            }

            /// <summary>Every shown part's key; a part repeating another has that part's key.</summary>
            internal Dictionary<WordPartView, string> KeyOf { get; } = new();

            /// <summary>The part the comparison read for each key.</summary>
            internal Dictionary<string, WordPartView> KeyedParts { get; } = new(StringComparer.Ordinal);

            /// <summary>Parts the comparison didn't read, each with the part of the same type and content it read instead.</summary>
            internal Dictionary<WordPartView, WordPartView> Twins { get; } = new();
        }

        /// <summary>
        /// What the redline of one comparison writes outside the stories the comparison paired. It is active while the
        /// tracked-changes document is written, so deleted copies of source text can keep the notes they reference.
        /// </summary>
        private sealed partial class RedlineStories : IDisposable {
            private static readonly AsyncLocal<RedlineStories?> ActiveStories = new();

            private readonly RedlineStories? _previous;
            private readonly WordPackageView _source;
            private readonly WordPackageView _target;
            private readonly WordComparisonOptions _options;
            private readonly Dictionary<RunningStoryKind, (RunningStoryKeys Source, RunningStoryKeys Target)> _keys = new();
            private readonly Dictionary<WordPartView, OfficeXmlNode> _targetOriginals = new();
            private readonly Dictionary<string, NoteStories> _notes = new(StringComparer.Ordinal);
            private readonly HashSet<string> _trackedDeletedParts;
            private readonly HashSet<string> _trackedInsertedParts;
            private readonly HashSet<string> _pictureOnlyDeletedParts;
            private readonly HashSet<string> _pictureOnlyInsertedParts;
            private readonly bool _tracksImages;
            private readonly bool _tracksRunFormatting;
            private bool _reservesNotes = true;
            private readonly HashSet<string> _targetStoryKeys;
            private readonly HashSet<OfficeXmlNode> _copiedSources = new();
            private readonly HashSet<OfficeXmlNode> _rewrittenTargets = new();
            private readonly List<(OfficeXmlNode Source, Action Insert)> _deferredImages = new();
            // The target's own sections, read before the redline keeps the section breaks of deleted paragraphs.
            private readonly List<OfficeXmlNode> _targetSections;

            private RedlineStories(WordPackageView source, WordPackageView target, WordComparisonResult result, WordComparisonOptions options) {
                _previous = ActiveStories.Value;
                _source = source;
                _target = target;
                _options = options;
                _trackedDeletedParts = GetTrackedParts(source, result, options, WordComparisonChangeKind.Deleted, out _pictureOnlyDeletedParts);
                _trackedInsertedParts = GetTrackedParts(target, result, options, WordComparisonChangeKind.Inserted, out _pictureOnlyInsertedParts);
                _tracksImages = TracksImages(options);
                _targetSections = target.Main is { } targetMain ? GetSections(targetMain) : new List<OfficeXmlNode>();
                _tracksRunFormatting = options.TrackFormattingFindings && options.CompareRunFormatting && IncludesScope(options, WordComparisonScope.Run);
                _targetStoryKeys = new HashSet<string>(GetRedlineParagraphEntries(target).Select(entry => entry.PartKey)
                    .Concat(GetRedlineTableEntries(target).Select(entry => entry.PartKey)), StringComparer.Ordinal);
                foreach (RunningStoryKind kind in new[] { RunningStoryKind.Header, RunningStoryKind.Footer }) {
                    _keys[kind] = (new RunningStoryKeys(source.Main, kind), new RunningStoryKeys(target.Main, kind));
                    foreach (WordPartView part in _keys[kind].Target.KeyOf.Keys) {
                        OfficeXmlNode root = part.RootNamed(W, kind.RootName);
                        if (root.Exists) _targetOriginals[part] = root.Clone(preserveMarkup: true);
                    }
                    // A story its own section doesn't show has no key, but a later section can take it over and show it.
                    foreach (OfficeXmlNode section in _targetSections) {
                        foreach (string type in HeaderFooterTypes) {
                            if (OwnPart(target.Main!, section, kind, type, out _) is not { } part || _targetOriginals.ContainsKey(part)) continue;
                            OfficeXmlNode root = part.RootNamed(W, kind.RootName);
                            if (root.Exists) _targetOriginals[part] = root.Clone(preserveMarkup: true);
                        }
                    }
                }

                _notes["footnoteReference"] = new NoteStories(source.Main, target.Main, "footnote", WordPackageView.FootnotesRelationshipType,
                    main => GetReferencedFootnotes(main), FootnotesPart, FootnotesRoot);
                _notes["endnoteReference"] = new NoteStories(source.Main, target.Main, "endnote", WordPackageView.EndnotesRelationshipType,
                    main => GetReferencedEndnotes(main), EndnotesPart, EndnotesRoot);
            }

            internal static RedlineStories Begin(WordPackageView source, WordPackageView target, WordComparisonResult result, WordComparisonOptions options) {
                var stories = new RedlineStories(source, target, result, options);
                ActiveStories.Value = stories;
                return stories;
            }

            internal static RedlineStories? Active => ActiveStories.Value;
            internal BoxMoves Boxes { get; } = new();
            /// <summary>Runs put around bare text, breaks and tabs, which the comparison didn't number.</summary>
            internal HashSet<OfficeXmlNode> WrappedRuns { get; set; } = new();

            // The word diff may already have reserved a deleted note inside the
            // new shape. Its only reference must live on the restored body text.
            internal void ReleaseBoxNotes(List<OfficeXmlNode> boxes) {
                foreach (var box in boxes) {
                    foreach (var reference in box.DescendantElements(excludeUnknownContent: false).ToList()) {
                        if (reference.NamespaceId != W || !_notes.TryGetValue(reference.LocalName, out var notes) ||
                            !HasAncestorW(reference, "del") || !notes.Release(GetNoteId(reference))) continue;
                        reference.Remove();
                    }
                }
            }

            /// <summary>The redline being written.</summary>
            internal WordPackageView Target => _target;
            internal HashSet<OfficeXmlNode> RestoredControls { get; } = new();
            private readonly Dictionary<OfficeXmlNode, (RedlineImageEntry Original, RedlineImageEntry Partner)> _pairedPictures = new();
            private readonly List<(OfficeXmlNode Source, OfficeXmlNode Copy)> _pictureCopies = new();

            internal void PairPicture(RedlineImageEntry source, RedlineImageEntry target) =>
                _pairedPictures[source.ImageElement] = (source, target);

            // Match nodes at import time, before the copy is split into revisions.
            // One control can hold both retained and removed pictures.
            internal void TrackPictureCopies(OfficeXmlNode source, OfficeXmlNode copy) {
                if (!_tracksImages) return;
                using var copies = copy.DescendantElements(excludeUnknownContent: false).Where(IsRedlineImageElement).GetEnumerator();
                foreach (var image in source.DescendantElements(excludeUnknownContent: false).Where(IsRedlineImageElement)) {
                    if (!copies.MoveNext()) break;
                    _pictureCopies.Add((GetImageRedlineElement(image), GetImageRedlineElement(copies.Current)));
                }
            }

            internal bool LostPictureCopy(OfficeXmlNode image) =>
                _pairedPictures.TryGetValue(image, out var pair) && pair.Partner.SourceCopy.Exists && !pair.Partner.KeepsSourcePicture();

            internal bool NeedsDeletedPicture(OfficeXmlNode block) => _pairedPictures.Count != 0 &&
                block.DescendantElements(excludeUnknownContent: false).Where(IsRedlineImageElement)
                    .Any(image => _pairedPictures.TryGetValue(GetImageRedlineElement(image), out var pair) && !pair.Partner.KeepsSourcePicture());

            // A part can serve several sections. Each distinct output part needs
            // its own copy, as does each note or comment within a shared part.
            private static OfficeXmlNode PictureStory(OfficeXmlNode node) {
                while (node.Parent.Exists && !node.Is(W, "footnote") && !node.Is(W, "endnote") && !node.Is(W, "comment")) node = node.Parent;
                return node;
            }

            private static void DetachPictureRun(OfficeXmlNode run) {
                var revision = run.Parent;
                run.Remove();
                if (revision.Is(W, "del") && revision.FirstChild.IsNone) revision.Remove();
            }

            private void RemoveRepeatedPictures() {
                foreach (var (source, copy) in _pictureCopies) {
                    if (!_pairedPictures.TryGetValue(source, out var pair) || !RedlineImageEntry.SurvivesRejection(copy)) continue;
                    var partner = pair.Partner;
                    var other = partner.RejectedPicture;
                    if (PictureStory(copy) != PictureStory(other)) continue;
                    // Prefer the original position over a deletion beside the new
                    // picture, even when the new row would survive rejection.
                    if (partner.SourceCopy.IsAttached) {
                        DetachPictureRun(partner.SourceCopy);
                        continue;
                    }
                    if (!partner.KeepsSourcePicture()) continue;
                    var run = AncestorW(copy, "r");
                    if (run.IsNone) continue;
                    TopLevelChild(run, copy).Remove();
                    if (!run.Children().ToList().Any(child => !child.Is(W, "rPr"))) DetachPictureRun(run);
                }
            }

            // Copy an entire control, including its fields and relationships,
            // before suppressing the control pass's separate deleted copy.
            internal void RestoreCellControl(OfficeXmlNode cell, OfficeXmlNode control, OfficeXmlNode before = default) {
                var content = AppendStoryWrapper(cell, control, deleted: true);
                var copy = control.Is(W, "sdt") ? content.Parent : content;
                AppendDeletedStoryContent(content, control.Is(W, "sdt") ? control.Child(W, "sdtContent") : control, keepPictures: _tracksImages);
                if (_tracksImages) _copiedSources.Add(control);
                if (before.Exists) cell.Tree!.MoveWithLeadingMarkup(copy.Node, cell.Node, before.Node);
                TrackDeletedControlMarkup(copy, _options);
                RestoredControls.Add(control);
            }

            internal void RestoreCellParagraph(OfficeXmlNode cell, OfficeXmlNode paragraph, OfficeXmlNode before = default) {
                var copy = cell.InsertBefore(CreateDeletedStoryParagraph(cell, paragraph, _tracksImages), before);
                if (_tracksImages) _copiedSources.Add(paragraph);
                var controls = copy.DescendantElements(W, "sdt").ToList();
                foreach (var control in paragraph.DescendantElements(W, "sdt")) {
                    int match = controls.FindIndex(candidate => IsCopyOfContentControl(candidate, control));
                    if (match < 0) continue;
                    TrackDeletedMarkup(controls[match], _options);
                    controls.RemoveAt(match);
                    RestoredControls.Add(control);
                }
            }

            public void Dispose() => ActiveStories.Value = _previous;

            /// <summary>
            /// Whether content of the source story with <paramref name="partKey"/> goes in a story of its own (the target
            /// has no header, footer or note with that key), so the passes over paired stories leave it to this one.
            /// </summary>
            internal bool WritesSourceStory(string partKey) =>
                !string.Equals(partKey, BodyPartKey, StringComparison.Ordinal) && !_targetStoryKeys.Contains(partKey);

            /// <summary>
            /// The stories of one side with paragraphs or tables the redline tracks as deleted (source) or inserted
            /// (target), or paragraphs it tracks as changed, so a story is only added for findings the caller kept and
            /// asked to track. <paramref name="pictureOnly"/> gets the stories only picture findings are tracked for.
            /// </summary>
            private static HashSet<string> GetTrackedParts(WordPackageView document, WordComparisonResult result, WordComparisonOptions options, WordComparisonChangeKind changeKind, out HashSet<string> pictureOnly) {
                var parts = new HashSet<string>(StringComparer.Ordinal);
                var pictureParts = new HashSet<string>(StringComparer.Ordinal);
                List<RedlineParagraphEntry>? paragraphs = null;
                List<RedlineTableEntry>? tables = null;
                List<RedlineImageEntry>? images = null;
                foreach (WordComparisonFinding finding in result.Findings) {
                    bool modified = finding.ChangeKind == WordComparisonChangeKind.Modified;
                    if ((finding.ChangeKind != changeKind && !modified) || !ShouldTrackFinding(finding, options)) continue;
                    int? index = changeKind == WordComparisonChangeKind.Deleted ? finding.SourceIndex : finding.TargetIndex;
                    if (finding.Scope == WordComparisonScope.Paragraph && index is int paragraphIndex && paragraphIndex >= 0) {
                        paragraphs ??= GetRedlineParagraphEntries(document);
                        if (paragraphIndex < paragraphs.Count) parts.Add(paragraphs[paragraphIndex].PartKey);
                    } else if (!modified && finding.Scope == WordComparisonScope.Table && TryParseTableLocation(finding.Location, out int tableIndex) && tableIndex >= 0) {
                        tables ??= GetRedlineTableEntries(document);
                        if (tableIndex < tables.Count) parts.Add(tables[tableIndex].PartKey);
                    } else if (!modified && finding.Scope == WordComparisonScope.Image) {
                        int imageIndex = changeKind == WordComparisonChangeKind.Deleted ? GetSourceImageIndex(finding) : GetTargetImageIndex(finding);
                        images ??= GetRedlineImageEntries(document);
                        if (imageIndex >= 0 && imageIndex < images.Count) pictureParts.Add(images[imageIndex].PartKey);
                    }
                }

                pictureOnly = new HashSet<string>(pictureParts.Where(part => !parts.Contains(part)), StringComparer.Ordinal);
                parts.UnionWith(pictureParts);
                return parts;
            }

            /// <summary>
            /// The id a deleted copy of a source note reference takes, when the source note has no counterpart in the
            /// target: the note itself is written, as deleted, once the comparison's revisions are in. Null when the
            /// reference is left out, because the reference was copied already.
            /// </summary>
            internal string? KeepDeletedNoteReference(OfficeXmlNode reference, WordPartView? sourcePart) {
                if (!_reservesNotes || sourcePart == null || !ReferenceEquals(sourcePart.Package.OwnedPackage, _source.OwnedPackage) ||
                    !_notes.TryGetValue(reference.LocalName, out NoteStories? notes)) {
                    return null;
                }

                return notes.Reserve(GetNoteId(reference));
            }

            /// <summary>
            /// Writes the stories the target needs once the comparison's revisions are in. <paramref name="placed"/> gives
            /// what a source paragraph became in the redline.
            /// </summary>
            internal void Write(Func<OfficeXmlNode, OfficeXmlNode> placed) {
                if (TracksStories) RestoreRemovedSectionBreaks(placed);
                List<RedlineSection> sections = ReadSections(placed);
                bool sameSections = !TracksStories || HaveSameSections(sections);
                bool separatesEvenPages = TracksStories && IsHeaderFooterTypeVisible(_source.Main!, "even", default) &&
                    !IsHeaderFooterTypeVisible(_target.Main!, "even", default);
                // Headers and footers go first: a note reference they copy reserves its note for the note pass.
                foreach (RunningStoryKind kind in new[] { RunningStoryKind.Header, RunningStoryKind.Footer }) {
                    List<(WordPartView? Default, bool HidesEven)>? edited = separatesEvenPages ? ReadEvenPageStories(kind, sections) : null;
                    if (sameSections) WriteRunningStories(kind);
                    else WriteSectionStories(kind, sections);
                    if (!TracksStories) continue;
                    KeepHiddenStories(kind, "first", sections);
                    if (edited != null) WriteSeparateEvenStories(kind, sections, edited);
                    else KeepHiddenStories(kind, "even", sections);
                    AddEmptyDefaultStory(kind, sections);
                    CloseTableStories(kind, sections);
                }
                if (separatesEvenPages) SeparateEvenPages();
                if (TracksStories) TrackAddedSectionBreaks(sections, placed);
                foreach (RedlineSection section in sections) {
                    if (section.Target.Exists) TrackSectionProperties(section.Source, section.Target, _options);
                }
                foreach (NoteStories notes in _notes.Values) notes.Write(this);
                RemoveRepeatedPictures();
                // A header or footer no target section lines up with, or that the original doesn't show, isn't written, and its
                // pictures stay out as its text does: the body never held them. Other deleted pictures get a place of their own.
                if (_deferredImages.Count == 0) return;
                var restored = new HashSet<OfficeXmlNode>(_pictureCopies
                    .Where(item => RedlineImageEntry.SurvivesRejection(item.Copy)).Select(item => item.Source));
                foreach ((OfficeXmlNode source, Action insert) in _deferredImages) {
                    if (!restored.Contains(source) && !HasAncestorW(source, "hdr") && !HasAncestorW(source, "ftr")) insert();
                }
            }

            /// <summary>The headers and footers the comparison read together, as long as the redline still has the target's part.</summary>
            internal IEnumerable<(string Key, WordPartView SourcePart, OfficeXmlNode SourceRoot, WordPartView TargetPart, OfficeXmlNode TargetRoot)> PairedRunningStories() {
                foreach (KeyValuePair<RunningStoryKind, (RunningStoryKeys Source, RunningStoryKeys Target)> kind in _keys) {
                    foreach (KeyValuePair<string, WordPartView> read in kind.Value.Source.KeyedParts) {
                        if (!kind.Value.Target.KeyedParts.TryGetValue(read.Key, out WordPartView? targetPart)) continue;
                        OfficeXmlNode sourceRoot = read.Value.RootNamed(W, kind.Key.RootName);
                        OfficeXmlNode targetRoot = targetPart.RootNamed(W, kind.Key.RootName);
                        if (sourceRoot.Exists && targetRoot.Exists && targetRoot.IsAttached) yield return (read.Key, read.Value, sourceRoot, targetPart, targetRoot);
                    }
                }
            }

            /// <summary>The target's header or footer the comparison read together with the source's <paramref name="sourceRoot"/>.</summary>
            internal OfficeXmlNode PairedRunningStory(OfficeXmlNode sourceRoot) =>
                PairedRunningStories().FirstOrDefault(story => story.SourceRoot == sourceRoot).TargetRoot;

            /// <summary>
            /// Places a deleted image separately only if its containing block did not restore it.
            /// </summary>
            internal void DeferDeletedImage(OfficeXmlNode source, Action insert) => _deferredImages.Add((source, insert));

            /// <summary>
            /// Goes through the sections of both documents, matched by position, and makes each target section show a
            /// header or footer whose rejected revisions give the source section's and whose accepted revisions give the
            /// target section's.
            /// </summary>
            private void WriteRunningStories(RunningStoryKind kind) {
                WordPartView? sourceMain = _source.Main;
                WordPartView? targetMain = _target.Main;
                if (sourceMain == null || targetMain == null) return;

                (RunningStoryKeys sourceKeys, RunningStoryKeys targetKeys) = _keys[kind];
                var sourceKeySet = new HashSet<string>(sourceKeys.KeyOf.Values, StringComparer.Ordinal);
                List<OfficeXmlNode> sourceSections = GetSections(sourceMain);
                List<OfficeXmlNode> targetSections = _targetSections;
                var copiedTwins = new Dictionary<WordPartView, WordPartView?>();
                foreach (string type in HeaderFooterTypes) {
                    WordPartView? sourceShown = null;
                    WordPartView? targetShown = null;
                    string? targetShownId = null;
                    (WordPartView? Source, WordPartView? Target)? written = null;
                    for (int index = 0; index < Math.Min(sourceSections.Count, targetSections.Count); index++) {
                        sourceShown = OwnPart(sourceMain, sourceSections[index], kind, type, out _) ?? sourceShown;
                        WordPartView? targetOwn = OwnPart(targetMain, targetSections[index], kind, type, out string? targetOwnId);
                        if (targetOwn != null) {
                            targetShown = targetOwn;
                            targetShownId = targetOwnId;
                            written = null;
                        }

                        bool keepsWritten = WriteRunningStory(kind, type, sourceKeys, targetKeys, sourceKeySet, copiedTwins,
                            sourceMain, targetMain, sourceSections[index], targetSections[index], sourceShown, targetShown, targetOwn, ref written);
                        if (keepsWritten || written == null) continue;

                        // An earlier section's story was written for other content: this section goes back to showing the target's own.
                        if (targetShownId != null) {
                            AddStoryReference(kind, targetSections[index], type, targetShownId);
                        } else {
                            AddRunningStory(kind, targetSections[index], type, null, null);
                        }

                        written = null;
                    }
                }
            }

            /// <summary>
            /// Writes what one target section needs for one header or footer type. True when the section shows the story
            /// <paramref name="written"/> names, either just added or one an earlier section has.
            /// </summary>
            private bool WriteRunningStory(RunningStoryKind kind, string type, RunningStoryKeys sourceKeys, RunningStoryKeys targetKeys,
                HashSet<string> sourceKeySet, Dictionary<WordPartView, WordPartView?> copiedTwins, WordPartView sourceMain, WordPartView targetMain,
                OfficeXmlNode sourceSection, OfficeXmlNode targetSection, WordPartView? sourceShown, WordPartView? targetShown, WordPartView? targetOwn,
                ref (WordPartView? Source, WordPartView? Target)? written) {
                WordPartView? source = IsHeaderFooterTypeVisible(sourceMain, type, sourceSection) ? sourceShown : null;
                bool targetVisible = IsHeaderFooterTypeVisible(targetMain, type, targetSection);
                WordPartView? target = targetVisible ? targetShown : null;
                string? sourceKey = source != null && sourceKeys.KeyOf.TryGetValue(source, out string? foundSourceKey) ? foundSourceKey : null;
                if (source != null && sourceKey == null) return false;

                if (target == null) {
                    if (source == null || !targetVisible || targetOwn != null) return false;
                    if (IsWritten(written, source, null)) return true;
                    if (!_trackedDeletedParts.Contains(sourceKey!)) return false;
                    AddRunningStory(kind, targetSection, type, source, null);
                    written = (source, null);
                    return true;
                }

                if (!targetKeys.KeyOf.TryGetValue(target, out string? targetKey)) return false;
                bool paired = source == null ? !sourceKeySet.Contains(targetKey) : string.Equals(sourceKey, targetKey, StringComparison.Ordinal);
                if (paired) {
                    // The comparison read the part this one repeats: give it the same revisions.
                    if (targetKeys.Twins.TryGetValue(target, out WordPartView? keyedPart) && copiedTwins.TryGetValue(target, out WordPartView? twinSource)) {
                        // An earlier section wrote this twin for its own source story. Its revisions fit this section only
                        // when the source stories match; otherwise the section gets a story of its own.
                        if (IsWritten(written, source, target)) return true;
                        if (ReferenceEquals(twinSource, source) || source != null && twinSource != null &&
                            HaveSameContent(source.RootNamed(W, kind.RootName), twinSource.RootNamed(W, kind.RootName)) ||
                            !_targetOriginals.TryGetValue(target, out OfficeXmlNode reusedOriginal)) return false;
                        // A twin left as it was still needs a story when this section's source formats its runs otherwise.
                        if (HaveSameMarkup(target.RootNamed(W, kind.RootName), reusedOriginal) && (source == null || !_tracksRunFormatting ||
                            HaveSameRunFormatting(source.RootNamed(W, kind.RootName), reusedOriginal))) return false;
                        AddRunningStory(kind, targetSection, type, source, target);
                        written = (source, target);
                        return true;
                    }
                    if (keyedPart != null) {
                        copiedTwins[target] = source;
                        // The revisions carry over only when both sides of this section match the pair the comparison read.
                        bool sameSource = source == null || !sourceKeys.KeyedParts.TryGetValue(sourceKey!, out WordPartView? keyedSource) ||
                            HaveSameContent(source.RootNamed(W, kind.RootName), keyedSource.RootNamed(W, kind.RootName));
                        // A part the comparison left as it was has no revisions to give, and the twin stays as it is too.
                        bool revised = _targetOriginals.TryGetValue(keyedPart, out OfficeXmlNode keyedOriginal) &&
                            !HaveSameMarkup(keyedPart.RootNamed(W, kind.RootName), keyedOriginal);
                        if (revised && sameSource && HaveSameOriginal(keyedPart, target)) {
                            CopyRunningStory(kind, keyedPart, target);
                        } else if (revised || source != null && (!sameSource || !HaveSameOriginal(keyedPart, target)) &&
                            _tracksRunFormatting &&
                            _targetOriginals.TryGetValue(target, out OfficeXmlNode twinOriginal) &&
                            !HaveSameRunFormatting(source.RootNamed(W, kind.RootName), twinOriginal)) {
                            // Same text, other formatting on either side: the twin keeps its own markup, with its own source story
                            // deleted before it. That holds even when the pair the comparison read had nothing to revise.
                            RewriteRunningStory(kind, target, source);
                        }
                    } else if (!targetKeys.Twins.ContainsKey(target) && source != null &&
                        sourceKeys.KeyedParts.TryGetValue(sourceKey!, out WordPartView? readSource) && !ReferenceEquals(readSource, source) &&
                        !HaveSameContent(source.RootNamed(W, kind.RootName), readSource.RootNamed(W, kind.RootName)) &&
                        _targetOriginals.TryGetValue(target, out OfficeXmlNode shownOriginal)) {
                        // The section shows the very part the comparison read with another source story of the same text, so
                        // that part's revisions are for the other story: the section gets a story of its own when they don't
                        // fit, or when its own source differs from the part in formatting the caller tracks.
                        if (IsWritten(written, source, target)) return true;
                        bool shownRevised = !HaveSameMarkup(target.RootNamed(W, kind.RootName), shownOriginal);
                        if (shownRevised || _tracksRunFormatting &&
                            !HaveSameRunFormatting(source.RootNamed(W, kind.RootName), shownOriginal)) {
                            AddRunningStory(kind, targetSection, type, source, target);
                            written = (source, target);
                            return true;
                        }
                    }
                    return false;
                }

                if (targetOwn != null) {
                    // The section names a part the comparison read with another source story. Once that part holds
                    // revisions for that story, this section gets a story of its own, so rejecting gives its own source.
                    bool revised = _targetOriginals.TryGetValue(target, out OfficeXmlNode ownOriginal) &&
                        !HaveSameMarkup(target.RootNamed(W, kind.RootName), ownOriginal);
                    // A deletion the caller tracks for this section's own source story needs the story too.
                    if (!revised && (sourceKey == null || !_trackedDeletedParts.Contains(sourceKey))) return false;
                    AddRunningStory(kind, targetSection, type, source, target);
                    written = (source, target);
                    return true;
                }
                if (IsWritten(written, source, target)) return true;
                // A story is added only for the deletion or insertion findings the caller kept and tracks.
                if (sourceKey != null ? !_trackedDeletedParts.Contains(sourceKey) : !_trackedInsertedParts.Contains(targetKey)) return false;
                AddRunningStory(kind, targetSection, type, source, target);
                written = (source, target);
                return true;
            }

            /// <summary>
            /// Adds a header or footer to a target section holding <paramref name="target"/>'s content, as the comparison
            /// read it, as inserted and <paramref name="source"/>'s content as deleted, and returns its relationship id.
            /// </summary>
            private string AddRunningStory(RunningStoryKind kind, OfficeXmlNode section, string type, WordPartView? source, WordPartView? target) {
                OfficeXmlNode root = CreateRunningStory(kind, out WordPartView part, out string id);

                // A story tracked for its pictures alone keeps its text out of the revisions: the caller didn't ask for it.
                (RunningStoryKeys sourceKeys, RunningStoryKeys targetKeys) = _keys[kind];
                string? sourceKey = source != null && sourceKeys.KeyOf.TryGetValue(source, out string? foundSourceKey) ? foundSourceKey : null;
                string? targetKey = target != null && targetKeys.KeyOf.TryGetValue(target, out string? foundTargetKey) ? foundTargetKey : null;
                bool sourcePicturesOnly = sourceKey != null && _pictureOnlyDeletedParts.Contains(sourceKey);
                bool targetPicturesOnly = targetKey != null && _pictureOnlyInsertedParts.Contains(targetKey);
                // A side with no tracked findings of its own follows the other: when that one is tracked for its pictures
                // alone, this side's text stays out of the revisions too.
                bool sourceUntracked = sourceKey == null || !_trackedDeletedParts.Contains(sourceKey);
                bool targetUntracked = targetKey == null || !_trackedInsertedParts.Contains(targetKey);
                (sourcePicturesOnly, targetPicturesOnly) = (sourcePicturesOnly || sourceUntracked && targetPicturesOnly,
                    targetPicturesOnly || targetUntracked && sourcePicturesOnly);
                if (target != null && _targetOriginals.TryGetValue(target, out OfficeXmlNode original)) {
                    _rewrittenTargets.Add(target.RootNamed(W, kind.RootName));
                    AppendInsertedStoryContent(root, original, target, part, targetPicturesOnly);
                    DeclareRequiredPrefixes(root, original);
                }
                OfficeXmlNode lastInserted = root.LastChild;
                if (source != null && sourcePicturesOnly) AppendDeletedStoryPictures(root, source.RootNamed(W, kind.RootName));
                else if (source != null) AppendDeletedStoryContent(root, source.RootNamed(W, kind.RootName));
                JoinReplacedStory(root, lastInserted);
                if (source != null) DeclareRequiredPrefixes(root, source.RootNamed(W, kind.RootName));
                EndStory(root);
                ReassignDrawingIds(root);

                AddStoryReference(kind, section, type, id);
                return id;
            }

            /// <summary>
            /// Makes a section reference the header or footer part with relationship <paramref name="id"/> for one type,
            /// in place of a reference it had for that type.
            /// </summary>
            private static void AddStoryReference(RunningStoryKind kind, OfficeXmlNode section, string type, string id) {
                foreach (OfficeXmlNode existing in section.Children(W, kind.ReferenceName).ToList()) {
                    if (string.Equals(existing.Attribute(W, "type") ?? "default", type, StringComparison.Ordinal)) existing.Remove();
                }
                OfficeXmlNode reference = section.CreateElement(W, kind.ReferenceName);
                reference.SetAttribute(W, "type", type);
                reference.SetAttribute(OfficeXmlNamespaces.Relationships, "id", id);
                OfficeXmlNode before = section.FirstChild;
                while (before.Exists && (before.Is(W, "headerReference") || before.Is(W, "footerReference"))) before = before.NextSibling;
                section.InsertBefore(reference, before);
            }

            /// <summary>Whether two target parts held the same markup before the redline changed either.</summary>
            private bool HaveSameOriginal(WordPartView first, WordPartView second) =>
                _targetOriginals.TryGetValue(first, out OfficeXmlNode firstOriginal) &&
                _targetOriginals.TryGetValue(second, out OfficeXmlNode secondOriginal) &&
                HaveSameMarkup(firstOriginal, secondOriginal);

            /// <summary>
            /// Whether two stories hold the same content and formatting, leaving out save ids and paragraph ids.
            /// </summary>
            private static bool HaveSameContent(OfficeXmlNode first, OfficeXmlNode second) {
                if (!first.Exists || !second.Exists) return false;
                var firstSignature = new System.Text.StringBuilder();
                var secondSignature = new System.Text.StringBuilder();
                AppendContentSignature(first, firstSignature, null);
                AppendContentSignature(second, secondSignature, null);
                return string.Equals(firstSignature.ToString(), secondSignature.ToString(), StringComparison.Ordinal);
            }

            /// <summary>
            /// Whether a source story and a target story hold the same runs, formatted alike: paragraph properties count
            /// only for the run formatting their paragraph style supplies, as each document defines it.
            /// </summary>
            private bool HaveSameRunFormatting(OfficeXmlNode source, OfficeXmlNode target) {
                if (!source.Exists || !target.Exists) return false;
                var sourceSignature = new System.Text.StringBuilder();
                var targetSignature = new System.Text.StringBuilder();
                AppendContentSignature(source, sourceSignature, GetComparisonStyles(_source.Main));
                AppendContentSignature(target, targetSignature, GetComparisonStyles(_target.Main));
                return string.Equals(sourceSignature.ToString(), targetSignature.ToString(), StringComparison.Ordinal);
            }

            /// <summary>
            /// Appends <paramref name="node"/>'s content to <paramref name="signature"/>. With <paramref name="runStyles"/>,
            /// for a check of run formatting alone, paragraph properties count only for the run formatting each
            /// paragraph's style supplies.
            /// </summary>
            private static void AppendContentSignature(OfficeXmlNode node, System.Text.StringBuilder signature, ComparisonStyles? runStyles) {
                if (runStyles != null && node.Is(W, "pPr")) return;
                if (runStyles != null && node.Is(W, "p")) {
                    // A paragraph style formats the runs too, through what it and the styles it's based on set for them.
                    var styleRunProperties = new List<OfficeXmlNode>();
                    MergeStyleProperties(styleRunProperties, runStyles, "paragraph", GetParagraphStyleId(node), "rPr",
                        IncludeEffectiveRunProperty, new HashSet<string>(StringComparer.Ordinal));
                    signature.Append(GetPropertySetSignature("rPr", styleRunProperties));
                }
                signature.Append('<').Append(node.NamespaceUri).Append(' ').Append(node.LocalName);
                foreach (OfficeXmlAttribute attribute in node.Attributes().Where(IsContentAttribute)
                    .OrderBy(attribute => attribute.NamespaceUri, StringComparer.Ordinal).ThenBy(attribute => attribute.LocalName, StringComparer.Ordinal)) {
                    signature.Append(' ').Append(attribute.NamespaceUri).Append(' ').Append(attribute.LocalName).Append('=').Append(attribute.Value);
                }
                signature.Append('>');
                bool hasChildren = false;
                foreach (OfficeXmlNode child in node.Children()) {
                    hasChildren = true;
                    AppendContentSignature(child, signature, runStyles);
                }
                if (!hasChildren) signature.Append(node.InnerText);
                signature.Append("</>");
            }

            private static bool IsContentAttribute(OfficeXmlAttribute attribute) =>
                attribute.NamespaceUri != "http://www.w3.org/2000/xmlns/" &&
                !(attribute.NamespaceUri == WordprocessingNamespaceUri && attribute.LocalName.StartsWith("rsid", StringComparison.Ordinal)) &&
                !(attribute.NamespaceUri == "http://schemas.microsoft.com/office/word/2010/wordml" && attribute.LocalName is "paraId" or "textId");

            private static bool HaveSameMarkup(OfficeXmlNode first, OfficeXmlNode second) =>
                first.Exists && second.Exists && first.OuterXmlPreservingMarkup().SequenceEqual(second.OuterXmlPreservingMarkup());

            /// <summary>
            /// Gives drawings copied into a story this pass writes ids of their own: the content they were copied from
            /// stays in the package, and a document can't hold two drawings with one id.
            /// </summary>
            private void ReassignDrawingIds(OfficeXmlNode root) {
                if (_target.Document is not { } document) return;
                WordDrawingIdAllocator.Reassign(document, root);
                RefreshClonedVmlIds(_target, root);
            }

            /// <summary>
            /// Rewrites <paramref name="part"/> in place as the part's own original content inserted and
            /// <paramref name="source"/>'s content deleted.
            /// </summary>
            private void RewriteRunningStory(RunningStoryKind kind, WordPartView part, WordPartView? source) {
                OfficeXmlNode root = part.RootNamed(W, kind.RootName);
                if (root.IsNone || !_targetOriginals.TryGetValue(part, out OfficeXmlNode original)) return;

                foreach (OfficeXmlNode child in root.Children().ToList()) child.Remove();
                _rewrittenTargets.Add(root);
                AppendInsertedStoryContent(root, original, part, part);
                OfficeXmlNode lastInserted = root.LastChild;
                if (source != null) AppendDeletedStoryContent(root, source.RootNamed(W, kind.RootName));
                JoinReplacedStory(root, lastInserted);
                if (source != null) DeclareRequiredPrefixes(root, source.RootNamed(W, kind.RootName));
                DeclareRequiredPrefixes(root, original);
                EndStory(root);
                ReassignDrawingIds(root);
            }

            /// <summary>Gives <paramref name="twin"/> the content of <paramref name="keyedPart"/>, with its revisions and relationships.</summary>
            private void CopyRunningStory(RunningStoryKind kind, WordPartView keyedPart, WordPartView twin) {
                OfficeXmlNode from = keyedPart.RootNamed(W, kind.RootName);
                OfficeXmlNode to = twin.RootNamed(W, kind.RootName);
                if (from.IsNone || to.IsNone) return;

                _rewrittenTargets.Add(to);
                foreach (OfficeXmlNode child in to.Children().ToList()) child.Remove();
                foreach (OfficeXmlNode child in from.Children().ToList()) {
                    OfficeXmlNode copy = InsertRedlineCopy(to, child.Clone(preserveMarkup: true));
                    CopyStoryRelationships(copy, keyedPart, twin);
                }

                ReassignDrawingIds(to);
            }

            /// <summary>
            /// Appends <paramref name="sourceRoot"/>'s content, or only <paramref name="blocks"/>, as deleted, with its formatting and pictures.
            /// </summary>
            private void AppendDeletedStoryContent(OfficeXmlNode container, OfficeXmlNode sourceRoot, bool? keepPictures = null, bool? keepTablePictures = null,
                List<OfficeXmlNode>? blocks = null) {
                // Pictures go in only when the caller compares and tracks images; otherwise the copy leaves them out.
                bool pictures = keepPictures ?? _tracksImages;
                bool tablePictures = keepTablePictures ?? pictures;
                foreach (OfficeXmlNode child in blocks ?? sourceRoot.Children().ToList()) {
                    if (child.Is(W, "p")) {
                        _copiedSources.Add(child);
                        container.Append(CreateDeletedStoryParagraph(container, child, pictures));
                    } else if (child.Is(W, "tbl")) {
                        _copiedSources.Add(child);
                        // The table keeps its structure and each paragraph becomes a deleted copy with its formatting,
                        // so rejecting the deletion gives back the source table; the copier moves their relationships.
                        OfficeXmlNode table = child.Clone(preserveMarkup: true);
                        WordPackageView.CopyGridNormalizationState(child, table);
                        OfficeXmlNode copied = InsertRedlineCopy(container, table);
                        List<OfficeXmlNode> sourceParagraphs = child.DescendantElements(W, "p").ToList();
                        List<OfficeXmlNode> copiedParagraphs = copied.DescendantElements(W, "p").ToList();
                        for (int index = 0; index < Math.Min(sourceParagraphs.Count, copiedParagraphs.Count); index++) {
                            copiedParagraphs[index].Parent.InsertBefore(CreateDeletedStoryParagraph(container, sourceParagraphs[index], tablePictures), copiedParagraphs[index]);
                            copiedParagraphs[index].Remove();
                        }

                        TrackTableRows(copied, "del");
                        RemoveEmptyWordColorAttributes(copied);
                    } else if (child.Is(W, "sdt") || child.Is(W, "customXml")) {
                        OfficeXmlNode content = AppendStoryWrapper(container, child, deleted: true);
                        AppendDeletedStoryContent(content, child.Is(W, "sdt") ? child.Child(W, "sdtContent") : child, pictures, tablePictures);
                    } else if (child.Is(Mc, "AlternateContent")) {
                        // Block-level compatibility markup: the branch the comparison read is what the story showed.
                        OfficeXmlNode branch = WordAlternateContentResolver.SelectBranch(child);
                        if (branch.Exists) AppendDeletedStoryContent(container, branch, pictures, tablePictures);
                    }
                }
            }

            private readonly List<(OfficeXmlNode Content, OfficeXmlNode SourceContent, bool InBody)> _deletedBlockControls = new();

            /// <summary>The redline's copy of each removed block control's content, by the source content it repeats.</summary>
            internal Dictionary<OfficeXmlNode, OfficeXmlNode> RefilledControls { get; } = new();

            /// <summary>
            /// Notes a placed deleted block control whose content <see cref="FillDeletedBlockControls"/> replaces once the
            /// image pass has placed removed pictures: its paragraphs would otherwise draw pictures that belong elsewhere.
            /// </summary>
            internal void DeferDeletedBlockControl(OfficeXmlNode content, OfficeXmlNode sourceContent, bool inBody) =>
                _deletedBlockControls.Add((content, sourceContent, inBody));

            /// <summary>
            /// Whether a source node is inside a removed block content control that gets its own content back. A node in a
            /// text box of the control's paragraphs isn't: the refill leaves their shapes out, so their content needs its own
            /// pass. A text box in a cell of the control's own table comes back with that table when it keeps its pictures.
            /// </summary>
            internal bool IsInDeletedBlockControl(OfficeXmlNode sourceNode) {
                if (sourceNode.Is(W, "tbl") ? IsInReplacedControl(sourceNode) : IsInReplacedBlock(sourceNode)) return true;
                bool inTextBox = false, textBoxInCell = false;
                for (OfficeXmlNode ancestor = sourceNode.Parent; !ancestor.IsNone; ancestor = ancestor.Parent) {
                    if (ancestor.Is(W, "txbxContent")) inTextBox = true;
                    if (ancestor.Is(W, "tc") && inTextBox) textBoxInCell = true;
                    if (RestoredControls.Contains(ancestor)) return true;
                    if (_deletedBlockControls.Any(control => control.SourceContent == ancestor)) {
                        return !inTextBox || textBoxInCell && RestoresTablePictures(ancestor);
                    }
                }
                return false;
            }

            /// <summary>
            /// Whether a source picture is in a table of a removed block content control that brings the table back with its
            /// pictures in their cells, so the image pass leaves it alone. The control restores its own tables when it is in
            /// no table cell or text box, where a later pass may rewrite its place; a text box in one of those tables' cells
            /// comes back with it. A table in a text box of the control is left to the table pass, which copies it with its
            /// pictures when it tracks tables.
            /// </summary>
            internal bool KeepsPictureInDeletedBlockControlTable(OfficeXmlNode sourceRun) {
                if (!_tracksImages) return false;
                if (IsInReplacedControl(sourceRun)) return true;
                bool inCell = false, inTextBox = false, inTextBoxTable = false, textBoxInCell = false;
                for (OfficeXmlNode ancestor = sourceRun.Parent; !ancestor.IsNone; ancestor = ancestor.Parent) {
                    if (ancestor.Is(W, "tc")) {
                        if (inTextBox) textBoxInCell = true;
                        inCell = true;
                    }
                    if (ancestor.Is(W, "txbxContent")) {
                        if (!inTextBox) inTextBoxTable = inCell;
                        inTextBox = true;
                    }
                    if (!_deletedBlockControls.Any(control => control.SourceContent == ancestor)) continue;
                    // A text box in a cell of the control's own table comes back with that cell's paragraph.
                    if (textBoxInCell && RestoresTablePictures(ancestor)) return true;
                    if (inTextBox) {
                        return inTextBoxTable && IncludesScope(_options, WordComparisonScope.Table) && _options.TrackTextFindings;
                    }
                    // The nearest removed control holds the cell.
                    return inCell && RestoresTablePictures(ancestor);
                }
                return false;
            }

            /// <summary>Whether a removed control brings its tables back with their pictures: not when it sits in a cell or text box.</summary>
            private bool RestoresTablePictures(OfficeXmlNode sourceContent) =>
                _tracksImages && !AncestorW(sourceContent, "tc").Exists && !AncestorW(sourceContent, "txbxContent").Exists;

            /// <summary>
            /// Replaces the content of each placed deleted block control with deleted copies of the source control's
            /// paragraphs and tables, so its fields, formatting and structure stay as Word's compare keeps them. Pictures
            /// of its paragraphs stay with the image pass: one it put in the control stays there, in its last paragraph that
            /// isn't in a text-only control. Pictures in its tables come back in their cells. Outside the body, a paragraph
            /// style the edited document doesn't define is left off: Word's compare shows such a header or footer paragraph without it.
            /// </summary>
            internal void FillDeletedBlockControls() {
                WriteReplacedBlocks();
                foreach ((OfficeXmlNode content, OfficeXmlNode sourceContent, bool inBody) in _deletedBlockControls) {
                    if (!content.IsAttached) continue;
                    List<OfficeXmlNode> pictures = content.DescendantElements(W, "p").ToList()
                        .SelectMany(paragraph => paragraph.Children().ToList())
                        .Where(child => !child.Is(W, "pPr") && (HasPicture(child) || child.DescendantElements(W, "object").Any())).ToList();
                    foreach (OfficeXmlNode child in content.Children().ToList()) child.Remove();
                    AppendDeletedStoryContent(content, sourceContent, keepPictures: false, keepTablePictures: RestoresTablePictures(sourceContent));
                    // The pictures go in the control's last paragraph that can hold one: a combo box, plain text or similar
                    // control takes text only.
                    OfficeXmlNode last = content.DescendantElements(W, "p").ToList()
                        .LastOrDefault(paragraph => pictures.Count == 0 || !IsInTextOnlyContentControl(paragraph));
                    if (last.IsNone) {
                        last = content.Append(content.CreateElement(W, "p"));
                        TrackParagraphMark(last, "del", _options);
                    }
                    foreach (OfficeXmlNode picture in pictures) {
                        picture.Remove();
                        last.Append(picture);
                    }
                    if (HasDescendant(content, W, "txbxContent")) TrackDeletedMarkup(content.Parent, _options);
                    RefilledControls[sourceContent] = content;
                    if (inBody) continue;

                    OfficeXmlNode styles = _target.Main is { } main ? StylesOf(main) : default;
                    var defined = new HashSet<string>(styles.Children(W, "style").ToList().Select(style => style.Attribute(W, "styleId") ?? string.Empty), StringComparer.Ordinal);
                    foreach (OfficeXmlNode style in content.DescendantElements(W, "pStyle").ToList()) {
                        if (style.Parent.Is(W, "pPr") && !defined.Contains(style.Attribute(W, "val") ?? string.Empty)) style.Remove();
                    }
                }
                _deletedBlockControls.Clear();
            }

            /// <summary>
            /// Appends the pictures of a source story as deleted, each in a deleted copy of its paragraph without the
            /// paragraph's text, for a story whose text findings the caller left out.
            /// </summary>
            private void AppendDeletedStoryPictures(OfficeXmlNode container, OfficeXmlNode sourceRoot) {
                // Only pictures survive this copy, so it reserves no notes: their references are dropped with the text.
                _reservesNotes = false;
                try {
                    AppendDeletedPictureParagraphs(container, sourceRoot);
                } finally {
                    _reservesNotes = true;
                }
            }

            private void AppendDeletedPictureParagraphs(OfficeXmlNode container, OfficeXmlNode sourceRoot) {
                foreach (OfficeXmlNode sourceParagraph in sourceRoot.DescendantElements(W, "p").ToList()) {
                    if (sourceParagraph.Parent.AncestorOrSelf(W, "p").Exists || !HasPicture(sourceParagraph)) continue;
                    // Only the pictures are copied: the paragraph's text and links stay unwritten.
                    foreach (OfficeXmlNode run in sourceParagraph.DescendantElements(W, "r")) {
                        if (HasPicture(run)) _copiedSources.Add(run);
                    }
                    OfficeXmlNode paragraph = CreateDeletedStoryParagraph(container, sourceParagraph, keepPictures: true);
                    foreach (OfficeXmlNode child in paragraph.Children().ToList()) {
                        if (!child.Is(W, "pPr") && !HasPicture(child)) child.Remove();
                    }
                    foreach (OfficeXmlNode run in paragraph.DescendantElements(W, "r").ToList()) {
                        if (run.Parent.AncestorOrSelf(W, "txbxContent").Exists) continue;
                        foreach (string text in new[] { "delText", "t", "tab" }) run.RemoveChildren(W, text);
                    }
                    container.Append(paragraph);
                }
            }

            /// <summary>
            /// Splits each run of <paramref name="content"/> holding both pictures and other content into runs of one
            /// kind each, in order and with the run's properties, so a picture is tracked without the text beside it.
            /// </summary>
            internal static void SplitPictureRuns(OfficeXmlNode content) {
                foreach (OfficeXmlNode run in content.DescendantElements(W, "r").ToList()) {
                    List<OfficeXmlNode> children = run.Children().ToList().Where(child => !child.Is(W, "rPr")).ToList();
                    if (!children.Any(child => IsPictureContent(child)) || children.All(child => IsPictureContent(child))) continue;
                    OfficeXmlNode properties = run.Child(W, "rPr");
                    OfficeXmlNode part = default;
                    bool? partHoldsPictures = null;
                    foreach (OfficeXmlNode child in children) {
                        bool picture = IsPictureContent(child);
                        if (partHoldsPictures != picture) {
                            part = run.Parent.InsertBefore(run.CreateElement(W, "r"), run);
                            if (properties.Exists) part.Append(properties.Clone(preserveMarkup: true));
                            partHoldsPictures = picture;
                        }
                        run.Tree!.MoveWithLeadingMarkup(child.Node, part.Node, OfficeXmlTree.NoNode);
                    }
                    run.Remove();
                }
            }

            private static bool IsPictureContent(OfficeXmlNode node) => node.Is(W, "drawing") || node.Is(W, "pict") || HasPicture(node);

            private static bool HasPicture(OfficeXmlNode node) =>
                node.DescendantElements(W, "drawing").Any() || node.DescendantElements(W, "pict").Any();

            /// <summary>
            /// Appends a copy of a block-level content control or custom XML element without its content, so the copied
            /// content keeps its wrapper and properties; returns the node the content goes in. A deleted copy leaves out
            /// the control's id and, unless the target has its custom XML, its data binding, as other deleted copies do.
            /// </summary>
            private OfficeXmlNode AppendStoryWrapper(OfficeXmlNode container, OfficeXmlNode wrapper, bool deleted) {
                OfficeXmlNode copy = InsertRedlineCopy(container, wrapper.Clone(preserveMarkup: true));
                bool control = copy.Is(W, "sdt");
                if (control && copy.Child(W, "sdtContent").IsNone) copy.Append(copy.CreateElement(W, "sdtContent"));
                foreach (OfficeXmlNode child in (control ? copy.Child(W, "sdtContent") : copy).Children().ToList()) {
                    if (!control && child.Is(W, "customXmlPr")) continue;
                    child.Remove();
                }

                if (deleted && control) {
                    foreach (OfficeXmlNode property in copy.Child(W, "sdtPr").Children().ToList()) {
                        if (property.NamespaceId == W && DeletedCopyDroppedControlProperties.Contains(property.LocalName) &&
                            !(property.LocalName == "dataBinding" && HasBindingStore(_target.Main, property))) {
                            property.Remove();
                        }
                    }
                }

                return control ? copy.Child(W, "sdtContent") : copy;
            }

            /// <summary>
            /// A deleted copy of a source story paragraph for <paramref name="context"/>'s part, with its pictures when
            /// <paramref name="keepPictures"/> is set: no other pass places the pictures of a story only this one writes.
            /// </summary>
            private OfficeXmlNode CreateDeletedStoryParagraph(OfficeXmlNode context, OfficeXmlNode sourceParagraph, bool keepPictures) {
                OfficeXmlNode paragraph = context.CreateElement(W, "p");
                List<OfficeXmlNode> content = CreateDeletedContent(sourceParagraph, context, _options, _options.RevisionDate ?? DateTimeOffset.UtcNow, keepPictures: keepPictures);
                string text = GetParagraphText(sourceParagraph);
                if (content.Count == 0 && text.Length > 0) content.Add(CreateDeletedRun(paragraph, text, _options));
                foreach (OfficeXmlNode child in content) paragraph.Append(child);
                TrackParagraphMark(paragraph, "del", _options);
                // A removed block control normally reuses pictures placed by the
                // image pass. Its partner can be in a row that rejection removes.
                if (!keepPictures && _pairedPictures.Count != 0 && WordPackageView.OwnedPartContaining(context) is { } part) {
                    // A restored group already carries the pictures in its text boxes.
                    var restored = new List<OfficeXmlNode>();
                    foreach (var image in sourceParagraph.DescendantElements(excludeUnknownContent: false)
                        .Where(IsRedlineImageElement).Select(GetImageRedlineElement).Distinct()) {
                        if (!_pairedPictures.TryGetValue(image, out var pair) || restored.Any(parent => image.IsInside(parent))) continue;
                        var deleted = pair.Partner.SourceCopy;
                        if (deleted.IsAttached && HasAncestorW(deleted, "tc") && PictureStory(deleted) == PictureStory(context)) {
                            DetachPictureRun(deleted);
                            paragraph.Append(WrapRunAsDeleted(paragraph, deleted, _options));
                            restored.Add(image);
                            continue;
                        }
                        if (pair.Partner.KeepsSourcePicture() && PictureStory(context) ==
                            PictureStory(pair.Partner.RejectedPicture)) continue;
                        var run = CloneImageRunForPart(paragraph, pair.Original, part, _target);
                        if (run.Exists) {
                            paragraph.Append(WrapRunAsDeleted(paragraph, run, _options));
                            restored.Add(image);
                        }
                    }
                }
                CopyDeletedParagraphProperties(_target, paragraph, sourceParagraph);
                return paragraph;
            }

            private void AppendInsertedStoryContent(OfficeXmlNode container, OfficeXmlNode originalRoot, WordPartView originalPart, WordPartView part, bool picturesOnly = false) {
                foreach (OfficeXmlNode child in originalRoot.Children().ToList()) {
                    if (picturesOnly) {
                        // The text stays as it is; only the pictures the caller tracks are marked inserted.
                        OfficeXmlNode copy = InsertRedlineCopy(container, child.Clone(preserveMarkup: true));
                        CopyStoryRelationships(copy, originalPart, part);
                        SplitPictureRuns(copy);
                        WrapUntrackedRuns(copy, "ins", _options, _options.RevisionDate ?? DateTimeOffset.UtcNow, HasPicture);
                    } else if (child.Is(W, "p")) {
                        OfficeXmlNode paragraph = InsertRedlineCopy(container, child.Clone(preserveMarkup: true));
                        CopyStoryRelationships(paragraph, originalPart, part);
                        // A picture the caller doesn't track stays out of the revision even when its run holds text too.
                        if (!_tracksImages) SplitPictureRuns(paragraph);
                        TrackInsertedParagraphContent(paragraph, _options);
                        WrapUntrackedRuns(paragraph, "ins", _options, _options.RevisionDate ?? DateTimeOffset.UtcNow, TracksRun);
                        TrackParagraphMark(paragraph, "ins", _options);
                    } else if (child.Is(W, "tbl")) {
                        OfficeXmlNode table = InsertRedlineCopy(container, child.Clone(preserveMarkup: true));
                        CopyStoryRelationships(table, originalPart, part);
                        if (!_tracksImages) SplitPictureRuns(table);
                        // The table's own markup stays: its paragraphs' content and marks are tracked as inserted where they are.
                        foreach (OfficeXmlNode paragraph in table.DescendantElements(W, "p").ToList()) {
                            WrapTrackedContent(paragraph, "ins", _options, _options.RevisionDate ?? DateTimeOffset.UtcNow);
                            TrackParagraphMark(paragraph, "ins", _options);
                        }
                        WrapUntrackedRuns(table, "ins", _options, _options.RevisionDate ?? DateTimeOffset.UtcNow, TracksRun);
                        TrackTableRows(table, "ins");
                        RemoveEmptyWordColorAttributes(table);
                    } else if (child.Is(W, "sdt") || child.Is(W, "customXml")) {
                        OfficeXmlNode content = AppendStoryWrapper(container, child, deleted: false);
                        CopyStoryRelationships(content.Is(W, "sdtContent") ? content.Parent : content, originalPart, part);
                        AppendInsertedStoryContent(content, child.Is(W, "sdt") ? child.Child(W, "sdtContent") : child, originalPart, part);
                    } else if (child.Is(Mc, "AlternateContent")) {
                        // Block-level compatibility markup: the branch the comparison read is what the story showed.
                        OfficeXmlNode branch = WordAlternateContentResolver.SelectBranch(child);
                        if (branch.Exists) AppendInsertedStoryContent(container, branch, originalPart, part);
                    }
                }
            }

            /// <summary>
            /// Marks every row of a copied table, nested tables included, as inserted or deleted, so resolving the
            /// revisions removes the table itself and not only its text.
            /// </summary>
            private void TrackTableRows(OfficeXmlNode table, string revisionName) {
                DateTimeOffset date = _options.RevisionDate ?? DateTimeOffset.UtcNow;
                foreach (OfficeXmlNode row in table.DescendantElements(W, "tr").ToList()) {
                    OfficeXmlNode properties = row.Child(W, "trPr");
                    if (properties.IsNone) {
                        OfficeXmlNode exceptions = row.Child(W, "tblPrEx");
                        properties = row.CreateElement(W, "trPr");
                        if (exceptions.Exists) exceptions.InsertAfterSelf(properties);
                        else row.InsertBefore(properties, row.FirstChild);
                    }

                    properties.RemoveChildren(W, "ins");
                    properties.RemoveChildren(W, "del");
                    OfficeXmlNode revision = row.CreateElement(W, revisionName);
                    SetRevisionAttributes(revision, _options.RevisionAuthor, date);
                    properties.InsertBefore(revision, properties.Child(W, "trPrChange"));
                }
            }

            /// <summary>
            /// A story's last paragraph mark stays: resolving the revisions leaves its paragraph, and a story that is
            /// empty or ends with a table gets an empty paragraph after it.
            /// </summary>
            /// <summary>Whether this pass copied <paramref name="sourceNode"/> into the redline as deleted content.</summary>
            internal bool CopiedSource(OfficeXmlNode sourceNode) {
                for (OfficeXmlNode node = sourceNode; node.Exists; node = node.Parent) {
                    if (_copiedSources.Contains(node)) return true;
                }
                return false;
            }

            /// <summary>Whether the caller compares and tracks images, so pictures a story pass copies get revisions.</summary>
            internal static bool TracksImages(WordComparisonOptions options) =>
                options.CompareImages && options.TrackFeatureFindings && IncludesScope(options, WordComparisonScope.Image);

            /// <summary>Whether the caller's scope filters keep findings of <paramref name="scope"/>.</summary>
            internal static bool IncludesScope(WordComparisonOptions options, WordComparisonScope scope) =>
                (options.IncludedScopes == null || options.IncludedScopes.Count == 0 || options.IncludedScopes.Contains(scope)) &&
                (options.ExcludedScopes == null || !options.ExcludedScopes.Contains(scope));

            /// <summary>Whether a run copied as inserted gets a revision: a picture only when the caller tracks images.</summary>
            private bool TracksRun(OfficeXmlNode run) => _tracksImages || !HasPicture(run);

            /// <summary>Whether this pass rewrote the target story whose root element is <paramref name="targetRoot"/> as inserted content.</summary>
            internal bool RewroteTarget(OfficeXmlNode targetRoot) => _rewrittenTargets.Contains(targetRoot);

            /// <summary>
            /// Declares on <paramref name="root"/> the prefixes that copied compatibility branches require, as
            /// <paramref name="from"/> declares them: the copy leaves the source root's declarations behind.
            /// </summary>
            private static void DeclareRequiredPrefixes(OfficeXmlNode root, OfficeXmlNode from) {
                if (from.IsNone) return;
                foreach (OfficeXmlNode choice in root.Descendants(Mc, "Choice")) {
                    foreach (string prefix in (choice.Attribute("Requires") ?? string.Empty).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)) {
                        if (choice.LookupNamespace(prefix) != null) continue;
                        string? uri = from.LookupNamespace(prefix);
                        if (uri != null) root.DeclareNamespace(prefix, uri);
                    }
                }
            }

            /// <summary>
            /// Lets the last inserted and the last deleted paragraph share the story's last mark, as paragraphs replaced in
            /// the body do, so neither accepting nor rejecting leaves an empty paragraph behind.
            /// </summary>
            private void JoinReplacedStory(OfficeXmlNode root, OfficeXmlNode lastInserted) {
                OfficeXmlNode firstDeleted = lastInserted.Exists ? lastInserted.NextSibling : default, last = root.LastChild;
                // Where a table or a control comes first, the new text shares the last removed paragraph.
                if (!HasMark(firstDeleted, "del")) firstDeleted = last;
                if (!HasMark(lastInserted, "ins") || !HasMark(last, "del")) return;

                // The last mark is the edited paragraph's, and rejecting gives it the original paragraph's properties.
                OfficeXmlNode edited = lastInserted.Child(W, "pPr").Clone(preserveMarkup: true);
                edited.Child(W, "rPr").RemoveChildren(W, "ins");
                OfficeXmlNode original = last.Child(W, "pPr");
                original.Remove();
                original.Child(W, "rPr").RemoveChildren(W, "del");
                edited.RemoveChildren(W, "pPrChange");
                if (_options.TrackFormattingFindings && !SameProperties(Without(original, "rPr", "sectPr"), Without(edited, "rPr", "sectPr"))) {
                    edited.Append(CreatePropertiesChange(edited, "pPrChange", original, _options));
                }
                last.InsertBefore(edited, last.FirstChild);

                OfficeXmlNode start = firstDeleted.Children().ToList().FirstOrDefault(child => !child.Is(W, "pPr"));
                foreach (OfficeXmlNode child in lastInserted.Children().ToList()) {
                    if (child.Is(W, "pPr")) continue;
                    child.Remove();
                    firstDeleted.InsertBefore(child, start);
                }
                lastInserted.Remove();

                static bool HasMark(OfficeXmlNode paragraph, string name) =>
                    paragraph.Is(W, "p") && paragraph.Child(W, "pPr").Child(W, "rPr").Child(W, name).Exists;
            }

            private static void EndStory(OfficeXmlNode root) {
                OfficeXmlNode last = root.LastChild;
                // A story can end inside a content control, as page numbers from Word's gallery do.
                while (last.Is(W, "sdt") || last.Is(W, "customXml")) last = last.Is(W, "sdt") ? last.Child(W, "sdtContent").LastChild : last.LastChild;
                if (!last.Is(W, "p")) {
                    root.Append(root.CreateElement(W, "p"));
                    return;
                }

                OfficeXmlNode mark = last.Child(W, "pPr").Child(W, "rPr");
                foreach (string name in new[] { "ins", "del" }) mark.RemoveChildren(W, name);
            }

            /// <summary>Points the relationship ids in copied content at relationships of the part that now holds it.</summary>
            internal static void CopyStoryRelationships(OfficeXmlNode content, WordPartView from, WordPartView to) {
                var elements = new List<OfficeXmlNode> { content };
                elements.AddRange(content.DescendantElements(excludeUnknownContent: false));
                foreach (OfficeXmlNode element in elements) {
                    foreach (OfficeXmlAttribute attribute in element.Attributes()) {
                        if (!string.Equals(attribute.NamespaceUri, OfficeRelationshipNamespace, StringComparison.Ordinal) || string.IsNullOrWhiteSpace(attribute.Value)) continue;
                        if (ReferenceEquals(from.Package.OwnedPackage, to.Package.OwnedPackage) &&
                            string.Equals(from.RawTarget(attribute.Value), to.RawTarget(attribute.Value), StringComparison.Ordinal) &&
                            to.RawTarget(attribute.Value) != null) {
                            continue;
                        }

                        // Within one package, a part the content relates to (a chart, an embedded object, a picture) is
                        // shared rather than copied; across packages only what CopyRelationship can copy comes along.
                        string? copied = ReferenceEquals(from.Package.OwnedPackage, to.Package.OwnedPackage) &&
                                         from.GetPartById(attribute.Value) is { } related && from.PartRelationshipType(attribute.Value) is { } relatedType
                            ? to.AddPartRelationship(relatedType, related.PartName)
                            : CopyRelationship(from, to, attribute.Value);
                        element.RemoveAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName);
                        if (copied != null) element.SetAttribute(OfficeXmlNamespaces.Relationships, attribute.LocalName, copied);
                    }
                }
            }

            /// <summary>Source notes the target has no note for, written as deleted notes for the deleted references to them.</summary>
            private sealed class NoteStories {
                private readonly string _noteName;
                private readonly string _relationshipType;
                private readonly Func<WordPartView, WordPartView?> _notesPart;
                private readonly Func<WordPartView?, OfficeXmlNode> _notesRoot;
                private readonly WordPartView? _targetMain;
                private readonly Dictionary<long, OfficeXmlNode> _sourceNotes = new();
                private readonly HashSet<long> _targetNotes = new();
                private readonly List<(OfficeXmlNode Note, long Id)> _reserved = new();
                private readonly HashSet<long> _reservedSourceIds = new();
                private long _nextId;

                internal NoteStories(WordPartView? sourceMain, WordPartView? targetMain, string noteName, string relationshipType,
                    Func<WordPartView, List<OfficeXmlNode>> referencedNotes, Func<WordPartView, WordPartView?> notesPart, Func<WordPartView?, OfficeXmlNode> notesRoot) {
                    _noteName = noteName;
                    _relationshipType = relationshipType;
                    _notesPart = notesPart;
                    _notesRoot = notesRoot;
                    _targetMain = targetMain;
                    if (sourceMain != null) {
                        foreach (OfficeXmlNode note in referencedNotes(sourceMain)) {
                            if (GetNoteId(note) is long id) _sourceNotes[id] = note;
                        }
                    }

                    if (targetMain == null) return;
                    foreach (OfficeXmlNode note in referencedNotes(targetMain)) {
                        if (GetNoteId(note) is long id) _targetNotes.Add(id);
                    }

                    // New notes are numbered after every note the target has, so none of them takes a number the comparison read.
                    OfficeXmlNode root = notesRoot(notesPart(targetMain));
                    long highest = 0;
                    if (root.Exists) {
                        foreach (OfficeXmlNode note in root.Children(W, noteName).ToList()) {
                            if (GetNoteId(note) is long id && id > highest) highest = id;
                        }
                    }
                    _nextId = highest + 1;
                }

                internal bool Release(long? reservedId) {
                    int index = _reserved.FindIndex(item => item.Id == reservedId);
                    if (index < 0 || GetNoteId(_reserved[index].Note) is not long id) return false;
                    _reserved.RemoveAt(index);
                    return _reservedSourceIds.Remove(id);
                }

                internal string? Reserve(long? sourceId) {
                    if (_targetMain == null || sourceId is not long id ||
                        !_sourceNotes.TryGetValue(id, out OfficeXmlNode note) || !_reservedSourceIds.Add(id)) {
                        return null;
                    }

                    long newId = _nextId++;
                    _reserved.Add((note, newId));
                    return newId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                }

                internal void Write(RedlineStories stories) {
                    if (_reserved.Count == 0 || _targetMain == null) return;
                    SeparateReplacedNotes(stories);
                    if (_reserved.Count == 0) return;
                    WordPartView part = _notesPart(_targetMain) ?? _targetMain.AddNotesPart(_noteName + "s", _relationshipType);
                    OfficeXmlNode root = _notesRoot(part);
                    if (root.IsNone) return;

                    foreach ((OfficeXmlNode sourceNote, long id) in _reserved) {
                        OfficeXmlNode note = root.CreateElement(W, _noteName);
                        note.SetAttribute(W, "id", id.ToString(System.Globalization.CultureInfo.InvariantCulture));
                        root.Append(note);
                        stories.AppendDeletedStoryContent(note, sourceNote);
                        DeclareRequiredPrefixes(root, sourceNote);
                        EndStory(note);
                        stories.ReassignDrawingIds(note);
                    }
                }

                /// <summary>
                /// A removed reference can have the number of a note the edited document has too, and their texts were compared
                /// as one note. When the edited document's reference is new, rejecting takes that note away, so the original's
                /// gets a copy of its own and the new one shows only its own text. When it stays, the note is still there.
                /// </summary>
                private void SeparateReplacedNotes(RedlineStories stories) {
                    var shared = _reserved.Where(item => GetNoteId(item.Note) is long id && _targetNotes.Contains(id)).ToList();
                    if (shared.Count == 0) return;
                    List<OfficeXmlNode> references = GetRedlineImageContainers(stories._target).SelectMany(story => story.Container.DescendantElements(W, _noteName + "Reference")).ToList();
                    OfficeXmlNode root = _notesRoot(_notesPart(_targetMain!));
                    foreach ((OfficeXmlNode Note, long Id) item in shared) {
                        long id = GetNoteId(item.Note)!.Value;
                        List<OfficeXmlNode> edited = references.Where(reference => GetNoteId(reference) == id).ToList();
                        if (edited.Count > 0 && edited.All(reference => reference.AncestorOrSelf(W, "ins").Exists || reference.AncestorOrSelf(W, "moveTo").Exists)) {
                            foreach (OfficeXmlNode note in root.Children(W, _noteName).ToList().Where(note => GetNoteId(note) == id).ToList()) {
                                foreach (OfficeXmlNode removed in note.DescendantElements(W, "del").ToList()) {
                                    if (!removed.IsAttached || removed.Attribute(W, "author") != stories._options.RevisionAuthor) continue;
                                    if (removed.Parent.Is(W, "trPr")) {
                                        OfficeXmlNode table = AncestorW(removed, "tbl");
                                        AncestorW(removed, "tr").Remove();
                                        if (TableRows(table).Count == 0) table.Remove();
                                        continue;
                                    }
                                    OfficeXmlNode paragraph = removed.Parent.Is(W, "rPr") ? AncestorW(removed, "p") : default;
                                    if (paragraph.Exists && note.Children(W, "p").ToList().Count > 1 && HasOnlyRemovedContent(paragraph)) paragraph.Remove();
                                    else removed.Remove();
                                }
                            }
                            continue;
                        }
                        foreach (OfficeXmlNode reference in references.Where(reference => GetNoteId(reference) == item.Id)) {
                            OfficeXmlNode run = reference.Parent;
                            reference.Remove();
                            if (!run.Children().ToList().Any(child => !child.Is(W, "rPr"))) run.Remove();
                        }
                        _reserved.Remove(item);
                    }
                }
            }
        }

        private static bool IsWritten((WordPartView? Source, WordPartView? Target)? written, WordPartView? source, WordPartView? target) =>
            written is { } story && ReferenceEquals(story.Source, source) && ReferenceEquals(story.Target, target);

        /// <summary>The section properties of a document in order: each section break's, then the body's last.</summary>
        private static List<OfficeXmlNode> GetSections(WordPartView mainPart) =>
            DescendantsW(DocumentRoot(mainPart), "sectPr")
                .Where(section => IsBodySibling(section) || section.Parent.Is(W, "pPr") && section.Parent.Parent.Is(W, "p"))
                .ToList();

        /// <summary>The header or footer part of a type that a section references itself, or null when it shows an earlier section's.</summary>
        private static WordPartView? OwnPart(WordPartView mainPart, OfficeXmlNode section, RunningStoryKind kind, string type, out string? relationshipId) {
            relationshipId = null;
            foreach (OfficeXmlNode reference in section.Children(W, kind.ReferenceName).ToList()) {
                if (GetHeaderFooterReferenceTypeKey(GetHeaderFooterReferenceType(reference)) != type ||
                    reference.Attribute(OfficeXmlNamespaces.Relationships, "id") is not string id ||
                    !string.Equals(mainPart.PartRelationshipType(id), kind.RelationshipType, StringComparison.Ordinal)) {
                    continue;
                }

                relationshipId = id;
                return mainPart.GetPartById(id);
            }

            return null;
        }
    }
}
