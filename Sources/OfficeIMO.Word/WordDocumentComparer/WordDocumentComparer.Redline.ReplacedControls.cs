using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Diff;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Tracked changes inside a block content control of several paragraphs, fields or tables, such as a table of contents.
    // Blocks both documents have stay as they are; the others are written whole, the new ones inserted and the old ones deleted.
    public static partial class WordDocumentComparer {
        /// <summary>Tracks the change of a block control's content block by block. False when its text is a single plain paragraph.</summary>
        private static bool TryTrackControlBlocks(OfficeXmlNode source, OfficeXmlNode target, WordPackageView document, WordComparisonOptions options) {
            if (source.IsNone || target.IsNone || RedlineStories.Active is not { } stories || IsPlainParagraph(source) && IsPlainParagraph(target)) return false;
            if (TryTrackCellParagraphs(source, target, document, options)) return true;
            return stories.DeferReplacedBlocks(source, target);

            static bool IsPlainParagraph(OfficeXmlNode content) {
                List<OfficeXmlNode> blocks = content.Children().ToList();
                return blocks.Count == 0 || blocks.Count == 1 && blocks[0].Is(W, "p") &&
                    !HasDescendant(blocks[0], W, "fldChar") && !HasDescendant(blocks[0], W, "fldSimple") && !HasPictures(blocks[0]);
            }
        }

        private sealed partial class RedlineStories {
            private readonly List<(OfficeXmlNode Content, List<OfficeXmlNode> Old, List<OfficeXmlNode> Replaced, OfficeXmlNode New, OfficeXmlNode Following)> _replacedBlocks = new();

            private readonly List<(OfficeXmlNode Source, List<(OfficeXmlNode Block, OfficeXmlNode Copy)> Kept)> _replacedControls = new();

            /// <summary>Whether a source table, picture or control is in a changed control whose blocks are compared here, so no other pass restores it.</summary>
            internal bool IsInReplacedControl(OfficeXmlNode sourceNode) =>
                _replacedControls.Count != 0 && _replacedControls.Any(control => sourceNode.IsInside(control.Source));

            /// <summary>Whether a source node is in a block that comes back whole beside its replacement in a changed control.</summary>
            private bool IsInReplacedBlock(OfficeXmlNode sourceNode) =>
                _replacedBlocks.Count != 0 && _replacedBlocks.Any(range => range.Old.Any(block => block == sourceNode || sourceNode.IsInside(block)));

            /// <summary>
            /// Notes the blocks of a control that changed. They are written once the picture and table passes have run, from
            /// copies taken here, so those passes neither see the restored blocks nor track the new ones a second time.
            /// </summary>
            internal bool DeferReplacedBlocks(OfficeXmlNode source, OfficeXmlNode target) {
                List<OfficeXmlNode> original = source.Children().ToList(), edited = target.Children().ToList();
                var kept = new List<OfficeXmlNode>(edited);
                foreach ((int oldStart, int oldEnd, int newStart, int newEnd) in ChangedBlocks(original, edited)) {
                    OfficeXmlNode copies = target.CreateElement(W, "sdtContent");
                    List<OfficeXmlNode> replaced = edited.GetRange(newStart, newEnd - newStart);
                    foreach (OfficeXmlNode block in replaced) copies.Append(block.Clone(preserveMarkup: true));
                    // The paragraph pass may have written removed text beside a control already; the old blocks bring it back.
                    foreach (OfficeXmlNode removed in copies.DescendantElements(W, "del").ToList()) {
                        if (removed.IsInside(copies) && removed.Parent.Is(W, "p") && removed.Attribute(W, "author") == _options.RevisionAuthor) removed.Remove();
                    }
                    _replacedBlocks.Add((target, original.GetRange(oldStart, oldEnd - oldStart), replaced, copies, newEnd < edited.Count ? edited[newEnd] : default));
                    kept.RemoveAll(replaced.Contains);
                }
                // The other passes pair tables, pictures and controls their own way, so the kept ones go back as they were.
                _replacedControls.Add((source, kept.Where(block => !IsTextParagraph(block)).Select(block => (block, block.Clone(preserveMarkup: true))).ToList()));
                return true;
            }

            private static bool IsTextParagraph(OfficeXmlNode block) => block.Is(W, "p") && !HasPicture(block) && !HasDescendant(block, W, "sdt");

            private void WriteReplacedBlocks() {
                foreach ((OfficeXmlNode content, List<OfficeXmlNode> old, List<OfficeXmlNode> replaced, OfficeXmlNode added, OfficeXmlNode following) in _replacedBlocks) {
                    if (!content.IsAttached || WordPackageView.OwnedPartContaining(content) is not { } part) continue;
                    foreach (OfficeXmlNode block in replaced) block.Remove();
                    OfficeXmlNode last = content.LastChild;
                    // The control keeps its last paragraph, so a table or control that ends one side comes last.
                    bool addedLast = following.IsNone && added.LastChild.Exists && !added.LastChild.Is(W, "p");
                    if (!addedLast) AppendAdded();
                    OfficeXmlNode lastInserted = content.LastChild;
                    AppendDeletedStoryContent(content, default, blocks: old);
                    for (OfficeXmlNode copy = lastInserted.Exists ? lastInserted.NextSibling : content.FirstChild; copy.Exists; copy = copy.NextSibling) {
                        if (HasPicture(copy)) ReassignDrawingIds(copy);
                    }
                    if (addedLast) AppendAdded();
                    if (following.IsNone) {
                        if (!addedLast && lastInserted != last) JoinReplacedStory(content, lastInserted);
                        continue;
                    }
                    List<OfficeXmlNode> written = content.Children().ToList();
                    foreach (OfficeXmlNode block in written.Skip(written.IndexOf(last) + 1)) {
                        block.Remove();
                        content.InsertBefore(block, following);
                    }

                    // The controls are new as well: without a mark of their own, rejecting would leave them empty.
                    void AppendAdded() {
                        int before = content.Children().ToList().Count;
                        AppendInsertedStoryContent(content, added, part, part);
                        foreach (OfficeXmlNode block in content.Children().ToList().Skip(before)) {
                            foreach (OfficeXmlNode control in new[] { block }.Concat(block.DescendantElements(W, "sdt")).ToList()) {
                                if (control.Is(W, "sdt") && !control.Parent.Is(W, "tbl") && !control.Parent.Is(W, "tr") && !HasAncestorW(control, "r")) {
                                    TrackMarkup(control, "customXmlInsRange", _options);
                                }
                            }
                        }
                    }
                }
                foreach ((OfficeXmlNode block, OfficeXmlNode copy) in _replacedControls.SelectMany(control => control.Kept)) {
                    if (!block.IsAttached) continue;
                    block.Parent.InsertBefore(copy, block);
                    block.Remove();
                }
                _replacedBlocks.Clear();
                _replacedControls.Clear();
            }

            /// <summary>The ranges of blocks that differ, each holding whole fields on both sides and, at the end, a block of each side.</summary>
            private List<(int OldStart, int OldEnd, int NewStart, int NewEnd)> ChangedBlocks(List<OfficeXmlNode> original, List<OfficeXmlNode> edited) {
                var ranges = new List<(int OldStart, int OldEnd, int NewStart, int NewEnd)>();
                OfficeDiffResult<string> diff = OfficeDiff.Compare(original.Select(Key).ToArray(), edited.Select(Key).ToArray(), StringComparer.Ordinal);
                int oldDone = 0, newDone = 0;
                foreach (OfficeDiffEdit edit in diff.Edits) {
                    if (edit.Operation is OfficeDiffOperation.Delete or OfficeDiffOperation.Insert) continue;
                    Add(edit.OldStart, edit.NewStart);
                    (oldDone, newDone) = (edit.OldStart + edit.OldLength, edit.NewStart + edit.OldLength);
                }
                Add(original.Count, edited.Count);

                int[] oldDepths = FieldDepths(original), newDepths = FieldDepths(edited);
                for (int index = 0; index < ranges.Count; index++) {
                    var range = ranges[index];
                    while (true) {
                        bool atEnd = range.OldEnd == original.Count && range.NewEnd == edited.Count;
                        bool opens = Lowest(oldDepths, range.OldStart, range.OldEnd) < oldDepths[range.OldStart] ||
                            Lowest(newDepths, range.NewStart, range.NewEnd) < newDepths[range.NewStart];
                        bool closes = oldDepths[range.OldEnd] > oldDepths[range.OldStart] || newDepths[range.NewEnd] > newDepths[range.NewStart];
                        // The control's last paragraph mark stays, so both sides need a paragraph for it.
                        bool oneSided = atEnd && (range.OldStart == range.OldEnd || range.NewStart == range.NewEnd);
                        if ((opens || oneSided) && range.OldStart > 0 && range.NewStart > 0) {
                            (range.OldStart, range.NewStart) = (range.OldStart - 1, range.NewStart - 1);
                            if (index > 0 && (ranges[index - 1].OldEnd > range.OldStart || ranges[index - 1].NewEnd > range.NewStart ||
                                ranges[index - 1].OldEnd == range.OldStart && ranges[index - 1].NewEnd == range.NewStart)) {
                                (range.OldStart, range.NewStart) = (ranges[index - 1].OldStart, ranges[index - 1].NewStart);
                                ranges.RemoveAt(--index);
                            }
                        } else if (closes && !atEnd) {
                            (range.OldEnd, range.NewEnd) = (range.OldEnd + 1, range.NewEnd + 1);
                            if (index + 1 < ranges.Count && ranges[index + 1].OldStart <= range.OldEnd && ranges[index + 1].NewStart <= range.NewEnd) {
                                (range.OldEnd, range.NewEnd) = (ranges[index + 1].OldEnd, ranges[index + 1].NewEnd);
                                ranges.RemoveAt(index + 1);
                            }
                        } else {
                            break;
                        }
                    }
                    ranges[index] = range;
                }
                return ranges;

                void Add(int oldEnd, int newEnd) {
                    if (oldEnd > oldDone || newEnd > newDone) ranges.Add((oldDone, oldEnd, newDone, newEnd));
                }

                // A paragraph's text with its field instructions; anything else, and a paragraph with pictures, by its whole markup.
                string Key(OfficeXmlNode block) {
                    if (IsTextParagraph(block)) {
                        return "p/" + NormalizeComparisonText(GetParagraphText(block), _options) + "/" +
                            string.Concat(block.DescendantElements(W, "instrText").Select(code => code.InnerText)) +
                            string.Concat(block.DescendantElements(W, "fldSimple").Select(field => field.Attribute(W, "instr")));
                    }
                    var signature = new System.Text.StringBuilder();
                    AppendContentSignature(block, signature, null);
                    // One relationship id can name different pictures in the two documents.
                    if (WordPackageView.OwnedPartContaining(block) is { } part) {
                        foreach (OfficeXmlNode picture in block.DescendantElements(excludeUnknownContent: false).Where(node => node.Is(Dml, "blip") || node.Is(Vml, "imagedata"))) {
                            string? id = picture.Attribute(OfficeXmlNamespaces.Relationships, "embed") ?? picture.Attribute(OfficeXmlNamespaces.Relationships, "id");
                            if (id != null) signature.Append(GetImageFingerprintText(part, id));
                        }
                    }
                    return signature.ToString();
                }

                // How many fields are open before each block and after the last.
                static int[] FieldDepths(List<OfficeXmlNode> blocks) {
                    var depths = new int[blocks.Count + 1];
                    for (int index = 0; index < blocks.Count; index++) {
                        depths[index + 1] = depths[index];
                        foreach (OfficeXmlNode mark in blocks[index].DescendantElements(W, "fldChar")) {
                            string? type = mark.Attribute(W, "fldCharType");
                            if (type == "begin") depths[index + 1]++;
                            else if (type == "end") depths[index + 1]--;
                        }
                    }
                    return depths;
                }

                static int Lowest(int[] depths, int start, int end) {
                    int lowest = depths[start];
                    for (int index = start + 1; index <= end; index++) lowest = Math.Min(lowest, depths[index]);
                    return lowest;
                }
            }
        }
    }
}
