using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Sections of the tracked-changes document as Word's compare writes them: the last sections of both documents are one
    // section, and so are two whose breaks end the same paragraph. Their page setup is tracked and their headers and
    // footers compared. The break of a removed or an added section shows that section's own headers and footers.
    public static partial class WordDocumentComparer {
        /// <summary>One section of the redline: where it stands in the original, in the edited document, or in both.</summary>
        private readonly struct RedlineSection {
            internal RedlineSection(OfficeXmlNode properties, OfficeXmlNode source, OfficeXmlNode target) {
                Properties = properties;
                Source = source;
                Target = target;
            }

            internal OfficeXmlNode Properties { get; }
            internal OfficeXmlNode Source { get; }
            internal OfficeXmlNode Target { get; }
        }

        /// <summary>Records the original's page setup on a section both documents have, when the edited one changed it.</summary>
        private static void TrackSectionProperties(OfficeXmlNode source, OfficeXmlNode section, WordComparisonOptions options) {
            if (!options.TrackFormattingFindings || source.IsNone || section.IsNone) return;
            var previous = section.CreateElement(W, "sectPr");
            foreach (OfficeXmlNode child in source.Children().ToList()) {
                if (!child.IsModelElement() || child.Is(W, "headerReference") || child.Is(W, "footerReference") || child.Is(W, "sectPrChange")) continue;
                previous.Append(ImportWordDiffElement(previous, child));
            }
            section.RemoveChildren(W, "sectPrChange");
            var current = section.Clone();
            foreach (string name in new[] { "headerReference", "footerReference" }) current.RemoveChildren(W, name);
            if (HaveSameSettings(previous, current)) return;
            WriteUnsetPageSetup(previous, section);
            WriteUnsetPageSetup(section, previous);
            OfficeXmlNode change = section.CreateElement(W, "sectPrChange");
            SetRevisionAttributes(change, options.RevisionAuthor, options.RevisionDate ?? DateTimeOffset.UtcNow);
            change.Append(previous);
            section.Append(change);
        }

        // What a page setting is in a section that does not name it. Word applies the new page setup over the recorded one,
        // so a setting only one of them names would stay in both.
        private static readonly (string Element, string Attribute, string Unset)[] UnsetPageSetup = {
            ("type", "val", "nextPage"), ("pgSz", "orient", "portrait"), ("pgSz", "code", "0"),
            ("pgMar", "header", "720"), ("pgMar", "footer", "720"), ("pgMar", "gutter", "0"),
            ("paperSrc", "first", "0"), ("paperSrc", "other", "0"), ("lnNumType", "countBy", "0"), ("lnNumType", "restart", "newPage"),
            ("pgNumType", "fmt", "decimal"), ("pgNumType", "chapStyle", "0"),
            ("cols", "num", "1"), ("cols", "space", "720"), ("cols", "equalWidth", "1"), ("vAlign", "val", "top"),
            ("textDirection", "val", "lrTb"), ("docGrid", "type", "default"), ("docGrid", "linePitch", "0"), ("docGrid", "charSpace", "0")
        };
        private static readonly (string Notes, string Name, string Unset)[] UnsetNoteSetup = {
            ("footnotePr", "pos", "pageBottom"), ("footnotePr", "numFmt", "decimal"), ("endnotePr", "numFmt", "lowerRoman")
        };
        private static readonly string[] PageSetupSwitches = { "noEndnote", "titlePg", "bidi", "rtlGutter" };

        /// <summary>Writes the settings <paramref name="other"/> names and <paramref name="setup"/> does not, as they are when unset.</summary>
        private static void WriteUnsetPageSetup(OfficeXmlNode setup, OfficeXmlNode other) {
            foreach ((string element, string attribute, string unset) in UnsetPageSetup) {
                OfficeXmlNode named = other.Child(W, element), own = setup.Child(W, element);
                string? value = named.IsNone ? null : named.Attribute(W, attribute);
                if (value == null || value == unset || (own.Exists && own.Attribute(W, attribute) != null)) continue;
                if (own.IsNone) {
                    own = setup.CreateElement(W, element);
                    setup.InsertOrdered(own, WSectPrView.Order);
                }
                own.SetAttribute(W, attribute, unset);
            }
            foreach (string name in PageSetupSwitches) {
                if (setup.Child(W, name).Exists || !IsOnOffEnabled(other.Child(W, name))) continue;
                OfficeXmlNode off = setup.CreateElement(W, name);
                off.SetAttribute(W, "val", "0");
                setup.InsertOrdered(off, WSectPrView.Order);
            }
            foreach ((string notes, string name, string unset) in UnsetNoteSetup) {
                OfficeXmlNode named = other.Child(W, notes).Child(W, name), own = setup.Child(W, notes);
                if (named.IsNone || named.Attribute(W, "val") == unset || own.Child(W, name).Exists) continue;
                if (own.IsNone) {
                    own = setup.CreateElement(W, notes);
                    setup.InsertOrdered(own, WSectPrView.Order);
                }
                OfficeXmlNode value = own.CreateElement(W, name);
                value.SetAttribute(W, "val", unset);
                // The position comes first, the number format after it and before the start and restart of the numbers.
                OfficeXmlNode position = own.Child(W, "pos");
                if (position.Exists) position.InsertAfterSelf(value);
                else own.InsertBefore(value, own.FirstChild);
            }
            if (setup.Child(W, "pgBorders").IsNone && other.Child(W, "pgBorders") is { Exists: true } borders) {
                OfficeXmlNode none = setup.CreateElement(W, "pgBorders");
                foreach (string side in new[] { "top", "left", "bottom", "right" }) {
                    if (borders.Child(W, side).IsNone) continue;
                    OfficeXmlNode line = none.Append(none.CreateElement(W, side));
                    line.SetAttribute(W, "val", "none");
                    line.SetAttribute(W, "sz", "0");
                    line.SetAttribute(W, "space", "0");
                    line.SetAttribute(W, "color", "auto");
                }
                setup.InsertOrdered(none, WSectPrView.Order);
            }
        }

        private sealed partial class RedlineStories {
            /// <summary>
            /// The redline's sections in order. <paramref name="placed"/> gives what a source paragraph became.
            /// </summary>
            private List<RedlineSection> ReadSections(Func<OfficeXmlNode, OfficeXmlNode> placed) {
                var lines = new List<RedlineSection>();
                if (_source.Main is not { } sourceMain || _target.Main is not { } targetMain) return lines;
                List<OfficeXmlNode> sections = GetSections(targetMain);
                var sources = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
                foreach (OfficeXmlNode source in GetSections(sourceMain)) {
                    OfficeXmlNode section;
                    if (source.Parent.Is(W, "pPr")) {
                        section = placed(source.Parent.Parent).Child(W, "pPr").Child(W, "sectPr");
                    } else {
                        section = sections.LastOrDefault();
                        if (section.Exists && section.Parent.Is(W, "pPr")) section = default;
                    }
                    if (section.Exists && !sources.ContainsKey(section)) sources.Add(section, source);
                }
                foreach (OfficeXmlNode section in sections) {
                    sources.TryGetValue(section, out OfficeXmlNode source);
                    lines.Add(new RedlineSection(section, source, _targetSections.Contains(section) ? section : default));
                }
                return lines;
            }

            /// <summary>
            /// Gives a paragraph both documents have the section break only the original has on it, with its mark removed. The
            /// edited document's mark follows in an added empty paragraph: accepting joins the two, and rejecting leaves the
            /// paragraph with the break.
            /// </summary>
            private void RestoreRemovedSectionBreaks(Func<OfficeXmlNode, OfficeXmlNode> placed) {
                if (_source.Main is not { } sourceMain) return;
                foreach (OfficeXmlNode source in GetSections(sourceMain)) {
                    OfficeXmlNode original = source.Parent.Parent;
                    if (!source.Parent.Is(W, "pPr") || !original.Parent.Is(W, "body")) continue;
                    OfficeXmlNode paragraph = placed(original);
                    OfficeXmlNode properties = paragraph.Child(W, "pPr");
                    if (!paragraph.Is(W, "p") || !paragraph.Parent.Is(W, "body") || properties.Child(W, "sectPr").Exists || !HasFollowingParagraph(paragraph)) continue;
                    if (!properties.Child(W, "rPr").Child(W, "del").Exists) {
                        if (HasParagraphMarkRevision(properties.Child(W, "rPr"))) continue;
                        OfficeXmlNode mark = paragraph.Parent.InsertBefore(paragraph.CreateElement(W, "p"), paragraph.NextSibling);
                        if (properties.Exists) InsertRedlineCopy(mark, Without(properties, "pPrChange"));
                        TrackParagraphMark(mark, "ins", _options);
                        TrackParagraphMark(paragraph, "del", _options);
                        properties = paragraph.Child(W, "pPr");
                    }
                    properties.InsertOrdered(ImportWordDiffElement(paragraph, source), WPPrView.Order);
                    KeepDeletedSectionBreak(properties, original);
                }
            }

            /// <summary>Whether the edited document has the section.</summary>
            internal bool IsEditedSection(OfficeXmlNode section) => _targetSections.Contains(section);

            /// <summary>
            /// Tracks the paragraph mark holding an added section's break, so rejecting the changes takes the section away.
            /// A paragraph the original has as well gets its own mark back in a removed empty paragraph after the break:
            /// rejecting joins the two, and accepting leaves the paragraph with the break.
            /// </summary>
            private void TrackAddedSectionBreaks(List<RedlineSection> lines, Func<OfficeXmlNode, OfficeXmlNode> placed) {
                Dictionary<OfficeXmlNode, OfficeXmlNode>? originals = null;
                foreach (RedlineSection line in lines) {
                    OfficeXmlNode paragraph = line.Properties.Parent.Parent;
                    if (line.Source.Exists || !paragraph.Is(W, "p") || !paragraph.Parent.Is(W, "body") ||
                        HasParagraphMarkRevision(paragraph.Child(W, "pPr").Child(W, "rPr"))) continue;
                    if (originals == null) {
                        originals = new Dictionary<OfficeXmlNode, OfficeXmlNode>();
                        foreach (OfficeXmlNode candidate in BodyOf(_source.Main).DescendantElements(W, "p")) {
                            OfficeXmlNode place = placed(candidate);
                            if (place.Exists && !originals.ContainsKey(place)) originals.Add(place, candidate);
                        }
                    }
                    TrackParagraphMark(paragraph, "ins", _options);
                    if (!originals.TryGetValue(paragraph, out OfficeXmlNode original)) continue;
                    OfficeXmlNode mark = paragraph.Parent.InsertBefore(paragraph.CreateElement(W, "p"), paragraph.NextSibling);
                    TrackParagraphMark(mark, "del", _options);
                    CopyDeletedParagraphProperties(_target, mark, original);
                }
            }

            // Whether the sections pair up one by one in order, as the comparison paired their headers and footers.
            private bool HaveSameSections(List<RedlineSection> lines) =>
                _source.Main is { } sourceMain && lines.All(line => line.Source.Exists && line.Target.Exists) &&
                lines.Count == GetSections(sourceMain).Count;

            private bool TracksStories => _options.TrackTextFindings && IncludesScope(_options, WordComparisonScope.Paragraph);

            /// <summary>
            /// Writes the headers or footers of sections that don't pair up in order. A later section shows an earlier one's
            /// story when it names none itself, so this follows what each section shows once the changes are accepted and
            /// once they are rejected, and names a story where either would be another one than the document had.
            /// </summary>
            private void WriteSectionStories(RunningStoryKind kind, List<RedlineSection> lines) {
                WordPartView sourceMain = _source.Main!;
                WordPartView targetMain = _target.Main!;
                (RunningStoryKeys sourceKeys, RunningStoryKeys targetKeys) = _keys[kind];

                // The comparison's revisions fit a part only where a section shows both sides of the pair it read.
                bool ReadTogether(WordPartView? source, WordPartView? target) =>
                    source != null && target != null &&
                    sourceKeys.KeyOf.TryGetValue(source, out string? sourceKey) && targetKeys.KeyOf.TryGetValue(target, out string? targetKey) &&
                    sourceKey == targetKey;
                // A part repeating another one the comparison read shows that one.
                WordPartView? Keyed(WordPartView? part) => part != null && targetKeys.Twins.TryGetValue(part, out WordPartView? keyed) ? keyed : part;
                bool Revised(WordPartView part) => _targetOriginals.TryGetValue(part, out OfficeXmlNode original) &&
                    !HaveSameMarkup(part.RootNamed(W, kind.RootName), original);

                var plans = new List<(string Type, OfficeXmlNode Section, WordPartView? Source, WordPartView? Target, bool Tracked)>();
                foreach (string type in HeaderFooterTypes) {
                    // What each section shows in either document, whether it names that story itself or takes it over.
                    var shown = new List<(WordPartView? SourceOwn, WordPartView? Source, WordPartView? TargetOwn, WordPartView? Target)>();
                    WordPartView? sourceShown = null, targetShown = null;
                    foreach (RedlineSection line in lines) {
                        WordPartView? sourceOwn = line.Source.Exists ? OwnPart(sourceMain, line.Source, kind, type, out _) : null;
                        WordPartView? targetOwn = line.Target.Exists ? OwnPart(targetMain, line.Target, kind, type, out _) : null;
                        sourceShown = sourceOwn ?? sourceShown;
                        targetShown = Keyed(targetOwn) ?? targetShown;
                        shown.Add((sourceOwn, sourceShown, targetOwn, targetShown));
                    }

                    // The story of a removed or an added section is itself removed or added when the next section both
                    // documents have takes it over and only one of them shows it there.
                    bool Tracks(int index) {
                        for (int next = index; next < lines.Count; next++) {
                            if (!lines[next].Source.Exists || !lines[next].Target.Exists) continue;
                            WordPartView? source = IsHeaderFooterTypeVisible(sourceMain, type, lines[next].Source) ? shown[next].Source : null;
                            WordPartView? target = IsHeaderFooterTypeVisible(targetMain, type, lines[next].Target) ? shown[next].Target : null;
                            return next == index || lines[index].Source.Exists && target == null && ReferenceEquals(source, shown[index].Source) ||
                                lines[index].Target.Exists && source == null && ReferenceEquals(target, shown[index].Target);
                        }
                        return false;
                    }

                    // Removed sections run into the next section both documents have. Where that one took its story over from
                    // them, Word shows the change of the story from the section it starts in.
                    WordPartView? JoinedTarget(int index) {
                        if (lines[index].Target.Exists) return null;
                        for (int next = index + 1; next < lines.Count && lines[next].Source.Exists && shown[next].SourceOwn == null; next++) {
                            if (!lines[next].Target.Exists) continue;
                            return IsHeaderFooterTypeVisible(sourceMain, type, lines[next].Source) &&
                                IsHeaderFooterTypeVisible(targetMain, type, lines[next].Target) ? shown[next].Target : null;
                        }
                        return null;
                    }

                    // What a section that names no story shows after the changes are accepted, and after they are rejected.
                    WordPartView? accepted = null, rejected = null;
                    for (int index = 0; index < lines.Count; index++) {
                        RedlineSection line = lines[index];
                        (_, sourceShown, WordPartView? targetOwn, targetShown) = shown[index];
                        bool sourceVisible = line.Source.Exists && IsHeaderFooterTypeVisible(sourceMain, type, line.Source);
                        bool targetVisible = line.Target.Exists && IsHeaderFooterTypeVisible(targetMain, type, line.Target);
                        if (!sourceVisible && !targetVisible) {
                            // A story no page shows keeps its reference: a later section can take it over.
                            if (targetOwn == null) continue;
                            accepted = targetOwn;
                            if (line.Source.Exists) rejected = targetOwn;
                            continue;
                        }
                        WordPartView? source = sourceVisible ? sourceShown : null;
                        WordPartView? joined = sourceVisible ? JoinedTarget(index) : null;
                        WordPartView? target = targetVisible ? targetShown : joined;
                        bool needed = targetOwn != null || index == 0 && source == null && joined != null || sourceVisible && !ReferenceEquals(rejected, source) ||
                            targetVisible && !ReferenceEquals(accepted, target);
                        if (!needed) continue;
                        plans.Add((type, line.Properties, source, target, joined != null || Tracks(index)));
                        if (line.Target.Exists) accepted = target;
                        if (line.Source.Exists) rejected = source;
                    }
                }

                var fitting = new HashSet<WordPartView>(plans.Where(plan => ReadTogether(plan.Source, plan.Target)).Select(plan => plan.Target!));
                foreach (WordPartView part in targetKeys.KeyOf.Keys.ToList()) {
                    if (!fitting.Contains(part) && Revised(part)) RestoreRunningStory(kind, part);
                }

                (string Type, WordPartView? Source, WordPartView? Target, string Id)? written = null;
                foreach ((string type, OfficeXmlNode section, WordPartView? source, WordPartView? target, bool tracked) in plans) {
                    OfficeXmlNode sourceRoot = source?.RootNamed(W, kind.RootName) ?? default;
                    OfficeXmlNode targetRoot = target?.RootNamed(W, kind.RootName) ?? default;
                    if (!tracked) {
                        // A removed or an added section goes with its break, so its stories need no revisions of their own.
                        if (target != null) ShowPlainStory(kind, section, type, target, _targetOriginals.TryGetValue(target, out OfficeXmlNode kept) ? kept : targetRoot);
                        else if (source != null) ShowPlainStory(kind, section, type, source, sourceRoot);
                    } else if (target != null && ReadTogether(source, target)) {
                        ShowTargetStory(section, kind, type, target);
                    } else if (source != null && target != null && HaveSameStory(source, sourceRoot, target, _targetOriginals.TryGetValue(target, out OfficeXmlNode original) ? original : targetRoot)) {
                        ShowPlainStory(kind, section, type, target, original.Exists ? original : targetRoot);
                    } else if (written is { } last && last.Type == type && ReferenceEquals(last.Source, source) && ReferenceEquals(last.Target, target)) {
                        AddStoryReference(kind, section, type, last.Id);
                    } else {
                        written = (type, source, target, AddRunningStory(kind, section, type, source, target));
                    }
                }
            }

            /// <summary>
            /// Keeps, as removed, the original's first-page or even-page stories the edited document has no counterpart for
            /// and doesn't show, as Word's compare does: rejecting the changes gives them back.
            /// </summary>
            private void KeepHiddenStories(RunningStoryKind kind, string type, List<RedlineSection> sections) {
                WordPartView? kept = null;
                foreach (RedlineSection section in sections) {
                    // From here on the sections show a story of the edited document.
                    if (OwnPart(_target.Main!, section.Properties, kind, type, out _) != null) break;
                    if (section.Source.IsNone || section.Target.Exists && IsHeaderFooterTypeVisible(_target.Main!, type, section.Target) ||
                        OwnPart(_source.Main!, section.Source, kind, type, out _) is not { } story ||
                        ReferenceEquals(story, kept) || !KeepsRemovedStory(kind, story)) continue;
                    AddRunningStory(kind, section.Properties, type, story, null);
                    kept = story;
                }
            }

            // A removal the caller left out of the comparison stays out.
            private bool KeepsRemovedStory(RunningStoryKind kind, WordPartView story) {
                OfficeXmlNode root = story.RootNamed(W, kind.RootName);
                return root.Exists && (!_keys[kind].Source.KeyOf.TryGetValue(story, out string? key) || _trackedDeletedParts.Contains(key) ||
                    InnerText(root).Trim().Length == 0 && !HasPicture(root));
            }

            // Whether a story shows anything: an empty table can have borders, and a field gets its text later.
            private static bool HasStoryContent(OfficeXmlNode root) =>
                InnerText(root).Trim().Length != 0 || HasPicture(root) ||
                new[] { "tbl", "pBdr", "shd", "instrText", "fldSimple", "sym", "object" }.Any(name => root.DescendantElements(W, name).Any());

            /// <summary>
            /// What each section of the edited document shows on even pages before the redline changes it: its default story, own
            /// or an earlier section's. Also whether it holds an even-page story of its own that it doesn't show.
            /// </summary>
            private List<(WordPartView? Default, bool HidesEven)> ReadEvenPageStories(RunningStoryKind kind, List<RedlineSection> sections) {
                var stories = new List<(WordPartView?, bool)>();
                WordPartView? shown = null;
                foreach (RedlineSection section in sections) {
                    bool hidesEven = false;
                    if (section.Target.Exists) {
                        shown = OwnPart(_target.Main!, section.Target, kind, "default", out _) ?? shown;
                        OfficeXmlNode even = OwnPart(_target.Main!, section.Target, kind, "even", out _)?.RootNamed(W, kind.RootName) ?? default;
                        hidesEven = even.Exists && HasStoryContent(even);
                    }
                    stories.Add((shown, hidesEven));
                }
                return stories;
            }

            /// <summary>
            /// Writes the even-page stories of a redline that takes separate even pages over from the original. The edited
            /// document shows its default story on those pages, so that one is added there, and accepting the changes keeps it.
            /// </summary>
            private void WriteSeparateEvenStories(RunningStoryKind kind, List<RedlineSection> sections, List<(WordPartView? Default, bool HidesEven)> edited) {
                WordPartView? shown = null, writtenSource = null, writtenTarget = null;
                for (int index = 0; index < sections.Count; index++) {
                    RedlineSection section = sections[index];
                    // An even-page story the edited document holds but doesn't show stays, unless it is empty.
                    if (edited[index].HidesEven) break;
                    if (section.Source.Exists) shown = OwnPart(_source.Main!, section.Source, kind, "even", out _) ?? shown;
                    WordPartView? source = shown != null && KeepsRemovedStory(kind, shown) ? shown : null;
                    OfficeXmlNode original = default;
                    WordPartView? target = edited[index].Default is { } story && _targetOriginals.TryGetValue(story, out original) && HasStoryContent(original) ? story : null;
                    // The section takes over what an earlier one was given, or shows nothing yet.
                    foreach (OfficeXmlNode reference in section.Properties.Children(W, kind.ReferenceName).ToList()) {
                        if (reference.Attribute(W, "type") == "even") reference.Remove();
                    }
                    if (ReferenceEquals(source, writtenSource) && ReferenceEquals(target, writtenTarget)) continue;
                    if (source != null && target != null && source.RootNamed(W, kind.RootName) is var sourceRoot &&
                        HaveSameStory(source, sourceRoot, target, original) && HaveSameContent(sourceRoot, original)) {
                        ShowPlainStory(kind, section.Properties, "even", target, original);
                    } else {
                        AddRunningStory(kind, section.Properties, "even", source, target);
                    }
                    (writtenSource, writtenTarget) = (source, target);
                }
            }

            /// <summary>Gives even pages headers and footers of their own. The setting has no tracked change.</summary>
            private void SeparateEvenPages() {
                OfficeXmlNode settings = _target.Main!.EnsureSettingsPart().RootNamed(W, "settings");
                if (settings.Exists) WordSettingsXml.SetChild(settings, settings.CreateElement(W, "evenAndOddHeaders"), WordSettingsXml.SettingsOrder);
            }

            /// <summary>
            /// Gives the first section an empty default header or footer when either document has any header, footer or notes
            /// part, as Word's compare does. It takes room on the page where the margin is narrower than its line.
            /// </summary>
            private void AddEmptyDefaultStory(RunningStoryKind kind, List<RedlineSection> sections) {
                WordPartView sourceMain = _source.Main!, targetMain = _target.Main!;
                if (sections.Count == 0 || OwnPart(targetMain, sections[0].Properties, kind, "default", out _) != null) return;
                bool hasStories = new[] { sourceMain, targetMain }.Any(main => new[] {
                    WordPackageView.HeaderRelationshipType, WordPackageView.FooterRelationshipType,
                    WordPackageView.FootnotesRelationshipType, WordPackageView.EndnotesRelationshipType
                }.Any(type => main.FirstPart(type) != null));
                if (!hasStories) return;

                AppendEmptyStoryParagraph(kind, CreateRunningStory(kind, out _, out string id));
                AddStoryReference(kind, sections[0].Properties, "default", id);
            }

            /// <summary>Closes the stories that end in a table with the empty paragraph Word gives them.</summary>
            private void CloseTableStories(RunningStoryKind kind, List<RedlineSection> sections) {
                foreach (RedlineSection section in sections) {
                    foreach (string type in HeaderFooterTypes) {
                        OfficeXmlNode root = OwnPart(_target.Main!, section.Properties, kind, type, out _)?.RootNamed(W, kind.RootName) ?? default;
                        if (root.Exists && root.Elements().LastOrDefault().Is(W, "tbl")) AppendEmptyStoryParagraph(kind, root);
                    }
                }
            }

            /// <summary>Adds an empty paragraph in the document's header or footer style, or with that style's spacing.</summary>
            private void AppendEmptyStoryParagraph(RunningStoryKind kind, OfficeXmlNode root) {
                OfficeXmlNode properties = root.Append(root.CreateElement(W, "p")).Append(root.CreateElement(W, "pPr"));
                string name = "paragraph\n" + kind.Name;
                string? style = new[] { _target.Main!, _source.Main! }.Select(main => StylesOf(main).Children(W, "style").ToList()
                    .FirstOrDefault(candidate => StyleNameKey(candidate) == name).Attribute(W, "styleId")).FirstOrDefault(value => !string.IsNullOrEmpty(value));
                if (style != null) {
                    properties.Append(properties.CreateElement(W, "pStyle")).SetAttribute(W, "val", style);
                } else {
                    // What Word's own header and footer styles set.
                    OfficeXmlNode spacing = properties.Append(properties.CreateElement(W, "spacing"));
                    spacing.SetAttribute(W, "after", "0");
                    spacing.SetAttribute(W, "line", "240");
                    spacing.SetAttribute(W, "lineRule", "auto");
                }
            }

            private static bool HaveSameStory(WordPartView source, OfficeXmlNode sourceRoot, WordPartView target, OfficeXmlNode targetRoot) =>
                string.Equals(GetHeaderFooterPartSignature(source, sourceRoot), GetHeaderFooterPartSignature(target, targetRoot), StringComparison.Ordinal);

            private void ShowTargetStory(OfficeXmlNode section, RunningStoryKind kind, string type, WordPartView part) {
                if (ReferenceEquals(OwnPart(_target.Main!, section, kind, type, out _), part)) return;
                string id = _target.Main!.AddPartRelationship(kind.RelationshipType, part.PartName);
                AddStoryReference(kind, section, type, id);
            }

            /// <summary>Makes a section show a story as its document has it, without revisions.</summary>
            private void ShowPlainStory(RunningStoryKind kind, OfficeXmlNode section, string type, WordPartView part, OfficeXmlNode root) {
                bool edited = _targetOriginals.TryGetValue(part, out OfficeXmlNode original);
                if (edited && HaveSameMarkup(part.RootNamed(W, kind.RootName), original)) {
                    ShowTargetStory(section, kind, type, part);
                    return;
                }
                OfficeXmlNode story = CreateRunningStory(kind, out WordPartView copy, out string id);
                foreach (OfficeXmlNode child in root.Children().ToList()) {
                    OfficeXmlNode added = InsertRedlineCopy(story, child.Clone(preserveMarkup: true));
                    CopyStoryRelationships(added, part, copy);
                }
                DeclareRequiredPrefixes(story, root);
                if (!edited) {
                    foreach (OfficeXmlNode properties in story.DescendantElements(W, "pPr").ToList()) CarryDeletedParagraphNumbering(_target, properties);
                }
                ReassignDrawingIds(story);
                AddStoryReference(kind, section, type, id);
            }

            /// <summary>Gives a part of the edited document its content back.</summary>
            private void RestoreRunningStory(RunningStoryKind kind, WordPartView part) {
                OfficeXmlNode root = part.RootNamed(W, kind.RootName);
                if (root.IsNone || !_targetOriginals.TryGetValue(part, out OfficeXmlNode original)) return;
                foreach (OfficeXmlNode child in root.Children().ToList()) child.Remove();
                foreach (OfficeXmlNode child in original.Children().ToList()) InsertRedlineCopy(root, child.Clone(preserveMarkup: true));
                _rewrittenTargets.Add(root);
            }

            private OfficeXmlNode CreateRunningStory(RunningStoryKind kind, out WordPartView part, out string relationshipId) {
                WordPartView mainPart = _target.Main!;
                OfficeOpcEditablePackage package = _target.OwnedPackage;
                string partName = WordPackagePartCopier.FreePartName(package, "/word/" + kind.Name + "1.xml");
                package.CreateXmlPart(partName, kind.ContentType, W, kind.RootName);
                relationshipId = package.AddRelationship(mainPart.PartName, kind.RelationshipType,
                    WordPackagePartCopier.RelationshipTarget(mainPart.PartName, partName), id: OfficeOpcEditablePackage.RandomRelationshipId());
                part = _target.OwnedPart(partName);
                return part.RootNamed(W, kind.RootName);
            }
        }
    }
}
