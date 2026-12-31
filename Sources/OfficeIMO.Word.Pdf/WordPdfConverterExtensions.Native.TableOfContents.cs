using System.Globalization;
using System.Text;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private sealed class NativeTableOfContentsEntry {
            public NativeTableOfContentsEntry(string text, int level, string destinationName, string? number, bool hidesPageNumber) {
                Text = text;
                Level = level;
                DestinationName = destinationName;
                Number = number;
                HidesPageNumber = hidesPageNumber;
            }

            /// <summary>For the stories other than the body, which hold no generated table of contents.</summary>
            internal static readonly IReadOnlyDictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>> None =
                new Dictionary<OfficeXmlNode, IReadOnlyList<NativeTableOfContentsEntry>>();

            public string Text { get; }
            public int Level { get; }
            public string DestinationName { get; }
            /// <summary>The number that the text starts with, when a tab stands after it.</summary>
            public string? Number { get; }
            public bool HidesPageNumber { get; }
        }

        // The headings do not hold the entries of an index or a list of captions, so the stored ones are all there is.
        private static bool ShowsNativeStoredEntries(WordTableOfContents contents) => contents.ShowsStoredEntries || contents.ListsOtherThanHeadings;

        private const string NativeHeadingDestinationPrefix = "officeimo-heading-";

        /// <summary>The bookmarks that have the name of a generated destination, as a document that was made from such a PDF can have.</summary>
        private static string[] GetNativeHeadingDestinationBookmarks(WordDocument document) => GetNativeLinkRoots(document)
            .SelectMany(root => root.ModelDescendants("bookmarkStart")).Select(bookmark => bookmark.WAttr("name")).OfType<string>()
            .Where(name => name.StartsWith(NativeHeadingDestinationPrefix, StringComparison.Ordinal)).ToArray();

        private static Dictionary<OfficeXmlNode, string> BuildNativeHeadingDestinations(WordDocument document, IEnumerable<string> bookmarkNames) {
            var destinations = new Dictionary<OfficeXmlNode, string>();
            var used = new HashSet<string>(bookmarkNames, StringComparer.Ordinal);
            var nextSuffixByBaseName = new Dictionary<string, int>(StringComparer.Ordinal);
            int headingIndex = 0;

            foreach (WordSection section in document.Sections) {
                foreach (WordElement element in EnumerateNativeTableOfContentsElements(section)) {
                    if (element is not WordParagraph paragraph ||
                        paragraph.Node().IsNone ||
                        GetNativeTableOfContentsHeadingLevel(paragraph) <= 0) {
                        continue;
                    }

                    string headingText = GetNativeParagraphDisplayText(paragraph);
                    if (string.IsNullOrWhiteSpace(headingText)) {
                        continue;
                    }

                    string? bookmarkName = GetNativeParagraphBookmarkNames(paragraph).FirstOrDefault();
                    string destinationName = bookmarkName ?? CreateNativeHeadingDestinationName(headingText, ++headingIndex, used, nextSuffixByBaseName);
                    destinations[paragraph.Node()] = destinationName;
                    used.Add(destinationName);
                }
            }

            return destinations;
        }

        private static string CreateNativeHeadingDestinationName(string text, int headingIndex, HashSet<string> used, Dictionary<string, int> nextSuffixByBaseName) {
            var builder = new StringBuilder(NativeHeadingDestinationPrefix);
            foreach (char ch in text) {
                if (char.IsLetterOrDigit(ch)) {
                    builder.Append(char.ToLowerInvariant(ch));
                } else if (builder[builder.Length - 1] != '-') {
                    builder.Append('-');
                }

                if (builder.Length >= 80) {
                    break;
                }
            }

            string baseName = builder.ToString().TrimEnd('-');
            if (baseName.Length <= "officeimo-heading".Length) {
                baseName = NativeHeadingDestinationPrefix + headingIndex.ToString(CultureInfo.InvariantCulture);
            }

            if (!used.Contains(baseName)) {
                nextSuffixByBaseName[baseName] = 2;
                return baseName;
            }

            int suffix = nextSuffixByBaseName.TryGetValue(baseName, out int nextSuffix) ? nextSuffix : 2;
            string name;
            do {
                name = baseName + "-" + suffix.ToString(CultureInfo.InvariantCulture);
                suffix++;
            } while (used.Contains(name));

            nextSuffixByBaseName[baseName] = suffix;
            return name;
        }

        private static IEnumerable<WordElement> EnumerateNativeTableOfContentsElements(WordSection section) {
            foreach (WordElement element in CollapseNativeParagraphElements(section.Elements)) {
                if (element is WordStructuredDocumentTag structuredDocumentTag) {
                    foreach (WordElement structuredElement in CollapseNativeParagraphElements(GetNativeStructuredBlockElements(structuredDocumentTag.Document, structuredDocumentTag.SdtBlockNode()))) {
                        yield return structuredElement;
                    }

                    continue;
                }

                yield return element;
            }
        }

        private static string GetNativeParagraphDisplayText(WordParagraph paragraph) {
            if (paragraph._document.EquationOccurrences(paragraph.Node()).Count > 0) {
                return AppendNativeTextWithEquation(paragraph.Text, paragraph);
            }
            if (paragraph.IsHyperlink && paragraph.Hyperlink != null) {
                return paragraph.Hyperlink.Text;
            }

            List<WordParagraph> runs = GetNativeRuns(paragraph);
            string text = runs.Count > 0
                ? string.Concat(runs.Where(run => !run.IsImage).Select(run => run.Text))
                : paragraph.Text;
            return AppendNativeTextWithEquation(text, paragraph);
        }

        private static int GetNativeTableOfContentsHeadingLevel(WordParagraph paragraph) {
            // Only a paragraph with a style is a heading, and runs ask for their paragraph's level,
            // so the style is looked for once per paragraph.
            if (WordRunFormatting.GetParagraphStyleId(paragraph) == null) {
                return 0;
            }

            WordParagraphStyle? style = paragraph.Style;
            if (!style.HasValue) {
                return 0;
            }

            return style.Value switch {
                WordParagraphStyle.Heading1 => 1,
                WordParagraphStyle.Heading2 => 2,
                WordParagraphStyle.Heading3 => 3,
                WordParagraphStyle.Heading4 => 4,
                WordParagraphStyle.Heading5 => 5,
                WordParagraphStyle.Heading6 => 6,
                WordParagraphStyle.Heading7 => 7,
                WordParagraphStyle.Heading8 => 8,
                WordParagraphStyle.Heading9 => 9,
                _ => 0
            };
        }

        /// <summary>
        /// The paragraph formatting of the document's TOC 1-9 style, so a table generated from the headings is laid out as
        /// Word lays out the entries it writes, and whether the style sets contextual spacing. The style is null when the
        /// document does not define it.
        /// </summary>
        private static (PdfCore.PdfParagraphStyle? Style, bool ContextualSpacing) CreateNativeTableOfContentsEntryStyle(WordDocument document, int level,
            NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
            WordParagraph paragraph = document.CreateDetachedStyledParagraph("TOC" + level.ToString(CultureInfo.InvariantCulture), "0");
            string? styleId = paragraph.Node().WChild("pPr").ChildVal("pStyle");
            if (styleId == null || !WordStyleCatalog.For(document).Contains(styleId)) return (null, false);
            return (CreateNativeParagraphStyle(paragraph, nativeDefaults, nativeFontMap), UsesNativeContextualSpacing(paragraph));
        }

        private static void RenderNativeTableOfContents(INativePdfFlow pdf, WordTableOfContents tableOfContent, IReadOnlyList<NativeTableOfContentsEntry> entries, double? contentWidth,
            NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
            var levelStyles = new Dictionary<int, (PdfCore.PdfParagraphStyle? Style, bool ContextualSpacing)>();
            // Each level read goes through the whole table of contents field, so it is read once rather than for each entry.
            int minLevel = tableOfContent.MinLevel;
            (ISet<int> withoutPageNumber, string separator) = tableOfContent.ReadPageNumberSwitches();
            separator = string.Join("\t", separator.Split('\t').Select(NormalizeNativeDirectText));
            PdfCore.PdfTableOfContentsEntry[] navigation = entries
                .Select(entry => {
                    if (!levelStyles.TryGetValue(entry.Level, out var levelStyle)) {
                        levelStyle = CreateNativeTableOfContentsEntryStyle(tableOfContent.Document, entry.Level, nativeDefaults, nativeFontMap);
                        levelStyles.Add(entry.Level, levelStyle);
                    }
                    return new PdfCore.PdfTableOfContentsEntry(NormalizeNativeDirectText(entry.Number == null ? entry.Text : entry.Text.Substring(entry.Number.Length + 1)),
                        entry.DestinationName, entry.Level, "Table of contents: " + NormalizeNativeDirectText(entry.Text)) {
                        ParagraphStyle = levelStyle.Style,
                        Number = entry.Number == null ? null : NormalizeNativeDirectText(entry.Number),
                        PageNumberSeparator = entry.HidesPageNumber || withoutPageNumber.Contains(entry.Level) ? null : separator
                    };
                }).ToArray();
            // Word shares the space between paragraphs: the next entry's space before is reduced by the declared space after.
            // Each level has its own TOC style, so contextual spacing drops the space between consecutive entries of one level.
            for (int index = 0; index + 1 < navigation.Length; index++) {
                PdfCore.PdfTableOfContentsEntry current = navigation[index], next = navigation[index + 1];
                if (current.ParagraphStyle == null || next.ParagraphStyle == null) continue;
                double declaredAfter = current.ParagraphStyle.SpacingAfter?.ToPoints() ?? 0D;
                double before = next.ParagraphStyle.SpacingBefore.GetValueOrDefault().ToPoints();
                bool contextual = current.Level == next.Level && levelStyles[current.Level].ContextualSpacing;
                if (contextual) {
                    current.ParagraphStyle = current.ParagraphStyle.Clone();
                    current.ParagraphStyle.SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D);
                }
                double sharedBefore = contextual ? 0D : nativeDefaults.AddsParagraphSpacing ? before : Math.Max(0D, before - declaredAfter);
                if (sharedBefore != before) {
                    next.ParagraphStyle = next.ParagraphStyle.Clone();
                    next.ParagraphStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(sharedBefore);
                }
            }
            if (navigation.Length > 0) {
                pdf.TableOfContents(new PdfCore.PdfTableOfContentsOptions {
                    Title = null,
                    // The entries of a style or field that the table names can have a level outside its range.
                    MinLevel = Math.Min(minLevel, navigation.Min(entry => entry.Level)),
                    MaxLevel = 9,
                    IndentPerLevel = global::OfficeIMO.OfficeLength.Points(22D),
                    Entries = navigation
                });
            }

            if (navigation.Length == 0) {
                string fallback = string.IsNullOrWhiteSpace(tableOfContent.TextNoContent)
                    ? "No table of contents entries found."
                    : tableOfContent.TextNoContent;
                pdf.Paragraph(builder => builder.AddText(NormalizeNativeDirectText(fallback)).FontSize(global::OfficeIMO.OfficeLength.Points(10.5D)));
            }
        }

    }
}
