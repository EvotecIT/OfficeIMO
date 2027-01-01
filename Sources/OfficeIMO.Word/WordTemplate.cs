using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using System.Collections;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    /// <summary>
    /// Binds ordinary <c>{{Name}}</c> placeholders, conditional blocks, and repeated blocks in a Word document.
    /// </summary>
    public static partial class WordTemplate {
        private static readonly Regex PlaceholderRegex = new Regex(
            @"\{\{\s*(?<name>[A-Za-z0-9_.-]+)\s*\}\}",
            RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        private static readonly Regex ConditionalMarkerRegex = new Regex(
            @"^\s*\{\{\s*(?<kind>[#/])\s*(?<name>[A-Za-z0-9_.-]+)\s*\}\}\s*$",
            RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        private static readonly Regex RepeatingMarkerRegex = new Regex(
            @"^\s*\{\{\s*(?<kind>#each|/each)\s+(?<name>[A-Za-z0-9_.-]+)\s*\}\}\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        /// <summary>
        /// Applies AOT-safe dictionary entries to a Word document. Nested objects must also be dictionaries; arbitrary objects are not reflected.
        /// </summary>
        public static WordTemplateResult Apply(
            WordDocument document,
            IEnumerable<KeyValuePair<string, object?>> values,
            WordTemplateOptions? options = null) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(values);

            var model = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, object?> pair in values) {
                if (model.ContainsKey(pair.Key)) {
                    throw new ArgumentException("Template dictionary keys must be unique ignoring case.", nameof(values));
                }
                model.Add(pair.Key, pair.Value);
            }

            return ApplyCore(document, model, allowReflection: false, options);
        }

        /// <summary>
        /// Applies a public-property object model to a Word document. Use the dictionary overload for trimming and NativeAOT-safe binding.
        /// </summary>
        [RequiresUnreferencedCode("Uses reflection over the supplied object graph. For trimming and NativeAOT, pass dictionary entries instead.")]
        public static WordTemplateResult Apply(
            WordDocument document,
            object model,
            WordTemplateOptions? options = null) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(model);

            return ApplyCore(document, model, allowReflection: true, options);
        }

        private static WordTemplateResult ApplyCore(
            WordDocument document,
            object model,
            bool allowReflection,
            WordTemplateOptions? options) {
            var state = new BindingState(document, options ?? new WordTemplateOptions());
            var scope = new OfficeTemplateScope(model, parent: null, allowReflection);

            foreach (var story in WordTemplateStories.EditStories(document)) {
                ProcessContainer(story.Root, story.Part, scope, state);
                if (state.RepeatedBlockCount > 0) WordContentParts.Separate(story.Root);
            }

            return new WordTemplateResult(
                state.PlaceholderCount,
                state.ReplacedPlaceholderCount,
                state.RepeatedBlockCount,
                state.ConditionalBlockCount,
                state.MissingValueNames);
        }

        private const int MaxExpansionDepth = 128;

        private static void ProcessContainer(OfficeXmlNode container, WordPartView part, OfficeTemplateScope scope, BindingState state, int depth = 0) {
            if (depth > MaxExpansionDepth)
                throw new InvalidDataException($"Word template blocks exceed the supported limit of {MaxExpansionDepth} levels.");
            foreach (OfficeXmlNode element in WordTemplateStories.WalkContainers(container, includeParagraphContent: true)) {
                if (element.Is(W, "p")) ReplacePlaceholders(element, part, scope, state);
                while (ProcessDirectBlocks(element, part, scope, state, depth)) { }
            }
        }

        private static bool ProcessDirectBlocks(OfficeXmlNode container, WordPartView part, OfficeTemplateScope scope, BindingState state, int depth) {
            List<OfficeXmlNode> elements = container.Elements().ToList();
            var stack = new List<BlockStart>();
            var blocks = new List<BlockRange>();

            for (int index = 0; index < elements.Count; index++) {
                OfficeXmlNode paragraph = elements[index];
                if (!paragraph.Is(W, "p") || !TryGetBlockMarker(paragraph, out BlockMarker marker)) {
                    continue;
                }

                if (marker.IsStart) {
                    stack.Add(new BlockStart(marker.Kind, marker.Name, index));
                    continue;
                }

                if (stack.Count == 0) {
                    throw new InvalidOperationException("Template block end marker '" + WordTemplateStories.MarkerText(paragraph) + "' has no matching start marker.");
                }

                BlockStart start = stack[stack.Count - 1];
                stack.RemoveAt(stack.Count - 1);
                if (start.Kind != marker.Kind || !string.Equals(start.Name, marker.Name, StringComparison.OrdinalIgnoreCase)) {
                    throw new InvalidOperationException("Template block end marker '" + WordTemplateStories.MarkerText(paragraph) + "' does not match the open '" + start.Name + "' block.");
                }

                if (stack.Count == 0) {
                    blocks.Add(new BlockRange(start.Kind, start.Name, start.Index, index));
                }
            }

            if (stack.Count > 0) {
                BlockStart start = stack[stack.Count - 1];
                throw new InvalidOperationException("Template block '" + start.Name + "' has no matching end marker.");
            }

            bool nestedBlocksExposed = false;
            foreach (BlockRange block in blocks.OrderByDescending(static item => item.StartIndex)) {
                if (block.Kind == BlockKind.Repeating) {
                    ExpandRepeatingBlock(elements, block, part, scope, state, depth);
                } else {
                    nestedBlocksExposed |= EvaluateConditionalBlock(elements, block, scope, state);
                }
            }

            return nestedBlocksExposed;
        }

        private static void ExpandRepeatingBlock(
            IReadOnlyList<OfficeXmlNode> elements,
            BlockRange block,
            WordPartView part,
            OfficeTemplateScope scope,
            BindingState state,
            int depth) {
            if (!scope.TryResolve(block.Name, out object? value)) {
                throw new InvalidOperationException("Repeating block '" + block.Name + "' was not supplied.");
            }
            if (!OfficeTemplateScope.TryGetEnumerable(value, out IEnumerable? items)) {
                throw new InvalidOperationException("Repeating block '" + block.Name + "' requires an enumerable value.");
            }

            List<OfficeXmlNode> templateElements = elements
                .Skip(block.StartIndex + 1)
                .Take(block.EndIndex - block.StartIndex - 1)
                .Where(element => element.LocalName != "extLst")
                .ToList();
            OfficeXmlNode insertionPoint = elements[block.StartIndex];
            state.ReleaseRepeatedTemplateBookmarkNames(templateElements);

            foreach (object? item in items!) {
                OfficeXmlNode working = WordTemplateStories.CreateStagingContainer(insertionPoint.Parent);
                foreach (OfficeXmlNode templateElement in templateElements) {
                    OfficeXmlNode clone = templateElement.Clone();
                    WordTable.CopyGridNormalizationState(templateElement, clone);
                    working.Append(clone);
                }

                state.NormalizeRepeatedClone(working);
                var itemScope = new OfficeTemplateScope(item, scope, scope.AllowReflection);
                ProcessContainer(working, part, itemScope, state, depth + 1);
                foreach (OfficeXmlNode generated in working.Elements().ToArray()) {
                    generated.Remove();
                    insertionPoint.Parent.InsertBefore(generated, insertionPoint);
                }
                state.RepeatedBlockCount++;
            }

            RemoveRange(elements, block.StartIndex, block.EndIndex);
        }

        private static bool EvaluateConditionalBlock(
            IReadOnlyList<OfficeXmlNode> elements,
            BlockRange block,
            OfficeTemplateScope scope,
            BindingState state) {
            if (!scope.TryResolve(block.Name, out object? value) || value is not bool include) {
                throw new InvalidOperationException("Conditional block '" + block.Name + "' requires a Boolean value.");
            }

            state.ConditionalBlockCount++;
            if (!include) {
                RemoveRange(elements, block.StartIndex, block.EndIndex);
                return false;
            }

            RemoveIfAttached(elements[block.EndIndex]);
            RemoveIfAttached(elements[block.StartIndex]);
            return true;
        }

        private static void ReplacePlaceholders(OfficeXmlNode paragraph, WordPartView part, OfficeTemplateScope scope, BindingState state) {
            List<TextSlice> slices = BuildTextSlices(paragraph);
            if (slices.Count == 0) return;

            string text = string.Concat(slices.Select(static slice => slice.Text.InnerText));
            MatchCollection matches = PlaceholderRegex.Matches(text);
            state.PlaceholderCount += matches.Count;

            for (int index = matches.Count - 1; index >= 0; index--) {
                Match match = matches[index];
                string name = match.Groups["name"].Value;
                if (!scope.TryResolve(name, out object? value)) {
                    state.MissingValueNames.Add(name);
                    if (state.Options.RemoveMissingPlaceholders) {
                        ReplaceWithText(slices, match.Index, match.Length, string.Empty);
                    }
                    continue;
                }

                if (value is WordTemplateImage image) {
                    ReplaceWithImage(paragraph, slices, match.Index, match.Length, image, part, state.Document);
                } else if (value is WordTemplateHyperlink hyperlink) {
                    ReplaceWithHyperlink(paragraph, slices, match.Index, match.Length, hyperlink, part);
                } else if (OfficeTemplateScope.IsScalar(value)) {
                    ReplaceWithText(slices, match.Index, match.Length, FormatScalar(value, state.Options.Culture));
                } else {
                    throw new InvalidOperationException("Placeholder '" + name + "' requires a scalar, WordTemplateImage, or WordTemplateHyperlink value.");
                }

                state.ReplacedPlaceholderCount++;
            }
        }

        private static List<TextSlice> BuildTextSlices(OfficeXmlNode paragraph) {
            var slices = new List<TextSlice>();
            int offset = 0;
            foreach (OfficeXmlNode text in WordFieldInventory.EnumerateFieldContent(paragraph)) {
                if (!text.Is(W, "t") || WordXmlNodes.Ancestor(text, W, "p") != paragraph) continue;
                string value = text.InnerText;
                if (value.Length == 0) continue;
                slices.Add(new TextSlice(text, offset, offset + value.Length));
                offset += value.Length;
            }
            return slices;
        }

        private static void ReplaceWithText(IReadOnlyList<TextSlice> slices, int start, int length, string replacement) {
            LocateSlices(slices, start, length, out TextSlice first, out TextSlice last);
            int firstOffset = start - first.Start;
            int lastOffset = start + length - last.Start;
            string before = first.Text.InnerText.Substring(0, firstOffset);
            string after = last.Text.InnerText.Substring(lastOffset);

            if (first.Text == last.Text) {
                SetText(first.Text, before + replacement + after);
                return;
            }

            SetText(first.Text, before + replacement);
            bool between = false;
            foreach (TextSlice slice in slices) {
                if (slice.Text == first.Text) {
                    between = true;
                    continue;
                }
                if (!between) continue;
                if (slice.Text == last.Text) {
                    SetText(slice.Text, after);
                    break;
                }
                SetText(slice.Text, string.Empty);
            }
        }

        private static void ReplaceWithImage(
            OfficeXmlNode paragraph,
            IReadOnlyList<TextSlice> slices,
            int start,
            int length,
            WordTemplateImage image,
            WordPartView part,
            WordDocument document) {
            OfficeXmlNode anchor = PrepareRichReplacement(paragraph, slices, start, length, out OfficeXmlNode suffixRun);
            OfficeXmlNode generated = CreateImageRun(part, document, paragraph, image);
            generated = anchor.InsertAfterSelf(generated);
            if (suffixRun.Exists) generated.InsertAfterSelf(suffixRun);
        }

        private static void ReplaceWithHyperlink(
            OfficeXmlNode paragraph,
            IReadOnlyList<TextSlice> slices,
            int start,
            int length,
            WordTemplateHyperlink hyperlink,
            WordPartView part) {
            OfficeXmlNode anchor = PrepareRichReplacement(paragraph, slices, start, length, out OfficeXmlNode suffixRun);
            OfficeXmlNode generated = anchor.InsertAfterSelf(CreateHyperlink(part, paragraph, hyperlink));
            if (suffixRun.Exists) generated.InsertAfterSelf(suffixRun);
        }

        private static OfficeXmlNode PrepareRichReplacement(
            OfficeXmlNode paragraph,
            IReadOnlyList<TextSlice> slices,
            int start,
            int length,
            out OfficeXmlNode suffixRun) {
            LocateSlices(slices, start, length, out TextSlice first, out TextSlice last);
            OfficeXmlNode firstRun = WordXmlNodes.Ancestor(first.Text, W, "r");
            OfficeXmlNode lastRun = WordXmlNodes.Ancestor(last.Text, W, "r");
            if (firstRun.IsNone || lastRun.IsNone)
                throw new InvalidOperationException("Template placeholders must be stored in Word text runs.");
            if (firstRun.Parent != paragraph || lastRun.Parent != paragraph)
                throw new InvalidOperationException("Image and hyperlink placeholders must be stored in direct paragraph text runs.");

            int firstOffset = start - first.Start;
            int lastOffset = start + length - last.Start;
            string before = first.Text.InnerText.Substring(0, firstOffset);
            string after = last.Text.InnerText.Substring(lastOffset);
            SetText(first.Text, before);
            suffixRun = default;
            if (first.Text != last.Text) {
                bool between = false;
                foreach (TextSlice slice in slices) {
                    if (slice.Text == first.Text) {
                        between = true;
                        continue;
                    }
                    if (!between) continue;
                    SetText(slice.Text, slice.Text == last.Text && firstRun != lastRun ? after : string.Empty);
                    if (slice.Text == last.Text) break;
                }
            }
            if (firstRun == lastRun && after.Length > 0) {
                suffixRun = paragraph.CreateElement(W, "r");
                OfficeXmlNode properties = firstRun.WChild("rPr");
                if (properties.Exists) suffixRun.Append(properties.Clone());
                SetText(suffixRun.Append(suffixRun.CreateElement(W, "t")), after);
            }
            return firstRun;
        }

        private static void LocateSlices(
            IReadOnlyList<TextSlice> slices,
            int start,
            int length,
            out TextSlice first,
            out TextSlice last) {
            int end = start + length;
            first = slices.First(slice => slice.Start <= start && start < slice.End);
            last = slices.First(slice => slice.Start < end && end <= slice.End);
        }

        private static void SetText(OfficeXmlNode text, string value) {
            text.SetInnerText(value);
            text.SetAttribute(Xml, "space", "preserve");
        }

        private static bool TryGetBlockMarker(OfficeXmlNode paragraph, out BlockMarker marker) {
            string text = WordTemplateStories.MarkerText(paragraph);
            Match repeating = RepeatingMarkerRegex.Match(text);
            if (repeating.Success) {
                marker = new BlockMarker(
                    BlockKind.Repeating,
                    repeating.Groups["name"].Value,
                    repeating.Groups["kind"].Value.StartsWith("#", StringComparison.Ordinal));
                return true;
            }

            Match conditional = ConditionalMarkerRegex.Match(text);
            if (conditional.Success) {
                marker = new BlockMarker(
                    BlockKind.Conditional,
                    conditional.Groups["name"].Value,
                    conditional.Groups["kind"].Value == "#");
                return true;
            }

            marker = default;
            return false;
        }

        private static string FormatScalar(object? value, CultureInfo culture) {
            if (value == null) return string.Empty;
            return OfficeIMO.OfficeRoundTripNumberText.FormatObject(value, culture) ?? string.Empty;
        }

        private static void RemoveRange(IReadOnlyList<OfficeXmlNode> elements, int start, int end) {
            for (int index = start; index <= end; index++) RemoveIfAttached(elements[index]);
        }

        private static void RemoveIfAttached(OfficeXmlNode element) {
            if (element.Parent.Exists && element.LocalName != "extLst") element.Remove();
        }

        private sealed class BindingState {
            internal BindingState(WordDocument document, WordTemplateOptions options) {
                Document = document;
                Options = options;
                foreach (OfficeXmlNode root in WordTemplateStories.Roots(document)) {
                    foreach (OfficeXmlNode bookmark in Descendants(root, "bookmarkStart")) {
                        string? id = bookmark.WAttr("id");
                        if (int.TryParse(id, NumberStyles.None, CultureInfo.InvariantCulture, out int numericId)) {
                            NextBookmarkId = Math.Max(NextBookmarkId, numericId + 1);
                        }
                        if (!string.IsNullOrWhiteSpace(bookmark.WAttr("name"))) {
                            string name = bookmark.WAttr("name")!;
                            BookmarkNames.Add(name);
                            BookmarkNameCounts[name] = BookmarkNameCounts.TryGetValue(name, out int count) ? count + 1 : 1;
                        }
                    }
                }
            }

            internal WordDocument Document { get; }
            internal WordTemplateOptions Options { get; }
            internal int PlaceholderCount { get; set; }
            internal int ReplacedPlaceholderCount { get; set; }
            internal int RepeatedBlockCount { get; set; }
            internal int ConditionalBlockCount { get; set; }
            internal HashSet<string> MissingValueNames { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            private HashSet<string> BookmarkNames { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            private Dictionary<string, int> BookmarkNameCounts { get; } = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            private int NextBookmarkId { get; set; }

            internal void ReleaseRepeatedTemplateBookmarkNames(IEnumerable<OfficeXmlNode> templateElements) {
                foreach (OfficeXmlNode bookmark in templateElements.SelectMany(element => Descendants(element, "bookmarkStart"))) {
                    string? name = bookmark.WAttr("name");
                    if (string.IsNullOrWhiteSpace(name) || !BookmarkNameCounts.TryGetValue(name!, out int count)) continue;
                    if (count > 1) {
                        BookmarkNameCounts[name!] = count - 1;
                    } else {
                        BookmarkNameCounts.Remove(name!);
                        BookmarkNames.Remove(name!);
                    }
                }
            }

            internal void NormalizeRepeatedClone(OfficeXmlNode root) {
                ReassignDrawings(Document, root);
                var bookmarkIds = new Dictionary<(OfficeXmlNode Branch, string Id), string>();
                var bookmarkNameMap = new Dictionary<(OfficeXmlNode Branch, string Name), string>();

                foreach (OfficeXmlNode start in Descendants(root, "bookmarkStart")) {
                    string oldId = start.WAttr("id") ?? string.Empty;
                    int identifier = NextBookmarkId++;
                    Document.ObserveBookmarkId(identifier);
                    string newId = identifier.ToString(CultureInfo.InvariantCulture);
                    start.SetAttribute(W, "id", newId);
                    if (oldId.Length > 0) bookmarkIds[(CompatibilityBranch(start.Parent), oldId)] = newId;

                    string oldName = start.WAttr("name") ?? "Bookmark";
                    string newName = ReserveBookmarkName(oldName);
                    start.SetAttribute(W, "name", newName);
                    if (oldName.Length > 0) bookmarkNameMap[(CompatibilityBranch(start.Parent), oldName.ToUpperInvariant())] = newName;
                }

                foreach (OfficeXmlNode end in Descendants(root, "bookmarkEnd")) {
                    string oldId = end.WAttr("id") ?? string.Empty;
                    if (FindBookmarkInScope(end, oldId, bookmarkIds) is { } newId) end.SetAttribute(W, "id", newId);
                }

                foreach (OfficeXmlNode hyperlink in Descendants(root, "hyperlink")) {
                    string oldAnchor = hyperlink.WAttr("anchor") ?? string.Empty;
                    if (FindBookmarkInScope(hyperlink, oldAnchor.ToUpperInvariant(), bookmarkNameMap) is { } newAnchor) hyperlink.SetAttribute(W, "anchor", newAnchor);
                }

                foreach (OfficeXmlNode element in WordFieldInventory.EnumerateFieldContent(root, reserveInactiveCompatibilityIds: true)) {
                    ReassignHexIdentifier(element, "paraId");
                    ReassignHexIdentifier(element, "textId");
                }
            }

            private string ReserveBookmarkName(string originalName) {
                string baseName = string.IsNullOrWhiteSpace(originalName) ? "Bookmark" : originalName;
                int suffix = 2;
                string candidate = baseName;
                while (!BookmarkNames.Add(candidate)) {
                    string suffixText = "_" + (suffix++).ToString(CultureInfo.InvariantCulture);
                    candidate = baseName.Substring(0, Math.Min(baseName.Length, 40 - suffixText.Length)) + suffixText;
                }
                BookmarkNameCounts[candidate] = 1;
                return candidate;
            }

            private static IEnumerable<OfficeXmlNode> Descendants(OfficeXmlNode root, string name) =>
                WordFieldInventory.EnumerateFieldContent(root, reserveInactiveCompatibilityIds: true).Where(element => element.Is(W, name));

            private static string? FindBookmarkInScope(OfficeXmlNode node, string identifier,
                Dictionary<(OfficeXmlNode Branch, string Identifier), string> replacements) {
                for (OfficeXmlNode branch = CompatibilityBranch(node.Parent); ; branch = CompatibilityBranch(branch.Parent)) {
                    if (replacements.TryGetValue((branch, identifier), out string? replacement)) return replacement;
                    if (branch.IsNone) return null;
                }
            }

            private static OfficeXmlNode CompatibilityBranch(OfficeXmlNode element) {
                for (; element.Exists; element = element.Parent) {
                    if (element.Is(Mc, "Choice") || element.Is(Mc, "Fallback")) return element;
                }
                return default;
            }

            private static void ReassignHexIdentifier(OfficeXmlNode element, string localName) {
                if (string.IsNullOrEmpty(WordXmlNodes.Attribute(element, W14, localName))) return;
                WordXmlNodes.SetAttribute(element, "w14", W14, localName,
                    Guid.NewGuid().ToString("N").Substring(0, 8).ToUpperInvariant());
            }
        }

        private enum BlockKind { Conditional, Repeating }

        private readonly struct BlockMarker {
            internal BlockMarker(BlockKind kind, string name, bool isStart) {
                Kind = kind;
                Name = name;
                IsStart = isStart;
            }
            internal BlockKind Kind { get; }
            internal string Name { get; }
            internal bool IsStart { get; }
        }

        private readonly struct BlockStart {
            internal BlockStart(BlockKind kind, string name, int index) {
                Kind = kind;
                Name = name;
                Index = index;
            }
            internal BlockKind Kind { get; }
            internal string Name { get; }
            internal int Index { get; }
        }

        private readonly struct BlockRange {
            internal BlockRange(BlockKind kind, string name, int startIndex, int endIndex) {
                Kind = kind;
                Name = name;
                StartIndex = startIndex;
                EndIndex = endIndex;
            }
            internal BlockKind Kind { get; }
            internal string Name { get; }
            internal int StartIndex { get; }
            internal int EndIndex { get; }
        }

        private readonly struct TextSlice {
            internal TextSlice(OfficeXmlNode text, int start, int end) {
                Text = text;
                Start = start;
                End = end;
            }
            internal OfficeXmlNode Text { get; }
            internal int Start { get; }
            internal int End { get; }
        }
    }
}
