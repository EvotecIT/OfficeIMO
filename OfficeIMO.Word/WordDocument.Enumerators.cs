using System.Text.RegularExpressions;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Provides enumerators for traversing document content.
    public partial class WordDocument {
        private static readonly TimeSpan DefaultRegexMatchTimeout = TimeSpan.FromSeconds(2);
        internal IEnumerable<WordParagraph> EnumerateBodyParagraphs() {
            if (_ownedModel is { } model) {
                foreach (WordParagraph paragraph in WordOwnedParagraphs.CollectStory(this, model.Document, model.Body)) {
                    yield return paragraph;
                }
                foreach (WordParagraph paragraph in EnumerateOwnedTableParagraphs(WordInlineCollections.Body(this), includeNestedTables: true)) {
                    yield return paragraph;
                }
                yield break;
            }

            foreach (var paragraph in WordSection.EnumerateParagraphsOfAllSections(this)) {
                yield return paragraph;
            }

            foreach (var table in this.TablesIncludingNestedTables) {
                foreach (var paragraph in table.Paragraphs) {
                    yield return paragraph;
                }
            }
        }

        internal IEnumerable<WordParagraph> EnumerateAllParagraphs() {
            foreach (var paragraph in EnumerateBodyParagraphs()) {
                yield return paragraph;
            }

            // Iterate headers/footers per section to avoid multi-section header warnings
            foreach (var sec in this.Sections) {
                var headers = sec.Headers;
                foreach (var p in EnumerateHeaderFooterParagraphs(headers.Default)) yield return p;
                foreach (var p in EnumerateHeaderFooterParagraphs(headers.Even)) yield return p;
                foreach (var p in EnumerateHeaderFooterParagraphs(headers.First)) yield return p;

                var footers = sec.Footers;
                foreach (var p in EnumerateHeaderFooterParagraphs(footers.Default)) yield return p;
                foreach (var p in EnumerateHeaderFooterParagraphs(footers.Even)) yield return p;
                foreach (var p in EnumerateHeaderFooterParagraphs(footers.First)) yield return p;
            }
        }

        internal void ForEachParagraph(Action<WordParagraph> action) {
            foreach (var paragraph in EnumerateAllParagraphs()) {
                action(paragraph);
            }
        }

        internal void ForEachRun(Action<WordParagraph> action) {
            foreach (var paragraph in EnumerateAllParagraphs()) {
                foreach (var run in paragraph.GetRuns()) {
                    action(run);
                }
            }
        }

        internal IEnumerable<WordParagraph> FindParagraphs(string text, StringComparison stringComparison = StringComparison.OrdinalIgnoreCase) {
            foreach (var paragraph in EnumerateAllParagraphs()) {
                if (paragraph.Text?.IndexOf(text, stringComparison) >= 0) {
                    yield return paragraph;
                }
            }
        }

        internal IEnumerable<WordParagraph> FindRunsRegex(string pattern) {
            return FindRunsRegex(pattern, DefaultRegexMatchTimeout);
        }

        internal IEnumerable<WordParagraph> FindRunsRegex(string pattern, TimeSpan matchTimeout) {
            var regex = new Regex(pattern, RegexOptions.None, matchTimeout);
            return FindRunsRegex(regex);
        }

        private IEnumerable<WordParagraph> FindRunsRegex(Regex regex) {
            foreach (var paragraph in EnumerateAllParagraphs()) {
                foreach (var run in paragraph.GetRuns()) {
                    if (run.Text != null && regex.IsMatch(run.Text)) {
                        yield return run;
                    }
                }
            }
        }

        internal IEnumerable<WordParagraph> SelectParagraphs(Func<WordParagraph, bool> predicate) {
            foreach (var paragraph in EnumerateAllParagraphs()) {
                if (predicate(paragraph)) {
                    yield return paragraph;
                }
            }
        }

        private IEnumerable<WordParagraph> EnumerateHeaderFooterParagraphs(WordHeaderFooter? headerFooter) {
            if (headerFooter == null) yield break;

            foreach (var paragraph in headerFooter.Paragraphs) {
                yield return paragraph;
            }

            if (_ownedModel != null) {
                foreach (WordParagraph paragraph in EnumerateOwnedTableParagraphs(headerFooter.StoryRoot, includeNestedTables: false)) {
                    yield return paragraph;
                }
                yield break;
            }

            foreach (var table in headerFooter.Tables) {
                foreach (var paragraph in table.Paragraphs) {
                    yield return paragraph;
                }
            }
        }

        private IEnumerable<WordParagraph> EnumerateOwnedTableParagraphs(OfficeXmlNode story, bool includeNestedTables) {
            foreach (OfficeXmlNode table in WordInlineCollections.StoryTables(story, includeNestedTables)) {
                foreach (OfficeXmlNode cell in WordInlineCollections.TableCells(table, includeNestedTables: false)) {
                    foreach (OfficeXmlNode paragraph in cell.WElements("p")) {
                        foreach (WordParagraph element in WordOwnedParagraphs.ProjectParagraph(this, paragraph)) yield return element;
                    }
                }
            }
        }
    }
}
