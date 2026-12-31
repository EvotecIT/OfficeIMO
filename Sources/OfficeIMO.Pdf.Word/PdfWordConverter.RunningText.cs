using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.OpenXml.Internal;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    internal static partial class PdfWordConverter {
        private const double RunningTextRowTolerancePoints = 3D;
        private static readonly Regex NumberPattern = new(@"(?<!\d)\d{1,6}(?!\d)", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        private static readonly Regex RomanPattern = new(@"(?<![\p{L}\p{N}])(?=[ivxlc])(?:c{0,3})(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})(?![\p{L}\p{N}])|(?<![\p{L}\p{N}])(?=[IVXLC])(?:C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})(?![\p{L}\p{N}])", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        private static readonly Regex PageTotalPattern = new(@"\A(?<separator>\s*(?:/|\p{L}{1,4})\s*)(?<total>\d{1,6})(?!\d)", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        private static readonly Regex SinglePageNumberPattern = new(@"\A(?:page\s+)?\d+(?:\s*(?:/|of)\s*\d+)?\z", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

        /// <summary>Headers and footers of the source pages, and which of them the Word document can carry.</summary>
        private sealed class RunningStories {
            private readonly RunningStory?[] _pages;
            private readonly bool _sectionPerPage;
            // One entry for all pages, or one for odd and one for even pages.
            private readonly string?[] _writtenSignatures = new string?[2];
            private readonly bool _differentEvenPages;
            private int _nextPageNumber = 1;
            private WordNumberFormat _numberFormat = WordNumberFormat.Decimal;

            internal RunningStories(PdfCore.PdfDocumentReadResult source, PdfWordExportOptions options, ImportNavigationMap navigation) {
                _pages = new RunningStory?[source.Pages.Count];
                _sectionPerPage = options.PreservePageBreaks && options.PreserveSourcePageSize;
                if (!options.ImportHeadersAndFooters || !options.ImportParagraphs) return;

                // The text with the page number left out, how far the number is from the place of the page, and its format.
                var templates = new Dictionary<(string Template, int Offset, WordNumberFormat Format), int>();
                for (int index = 0; index < _pages.Length; index++) {
                    options.CancellationToken.ThrowIfCancellationRequested();
                    PdfCore.PdfLogicalRunningText text = source.Pages[index].GetRunningText();
                    if (text.IsEmpty) continue;
                    var story = new RunningStory(source.Pages[index], text, index + 1, _pages.Length, _sectionPerPage);
                    story.FindLinks(options, navigation);
                    _pages[index] = story;
                    foreach ((string Template, int Offset, WordNumberFormat Format) template in story.PageNumberTemplates()) {
                        templates[template] = templates.TryGetValue(template, out int count) ? count + 1 : 1;
                    }
                }
                foreach (RunningStory? story in _pages) story?.ChoosePageNumbers(templates);

                // One section has one header, so it can carry the text only when every page prints the same.
                if (!_sectionPerPage && _pages.Select(static story => story?.Signature ?? string.Empty).Distinct(StringComparer.Ordinal).Count() > 1) {
                    Array.Clear(_pages, 0, _pages.Length);
                }
                _differentEvenPages = _sectionPerPage && HasDifferentEvenPages();
            }

            /// <summary>Whether the left and right pages of a book print texts of their own.</summary>
            private bool HasDifferentEvenPages() {
                if (_pages.Length < 4) return false;
                int changes = 0, changesPerSide = 0, number = 0;
                var last = new string?[2];
                string? previous = null;
                foreach (RunningStory? story in _pages) {
                    number = story?.PageNumber?.Value ?? number + 1;
                    string signature = story?.Signature ?? string.Empty;
                    if (signature != previous) changes++;
                    if (signature != last[number & 1]) changesPerSide++;
                    previous = last[number & 1] = signature;
                }
                return changesPerSide * 2 <= changes;
            }

            internal RunningStory? this[int pageIndex] => _pages[pageIndex];

            /// <summary>Writes the page's header and footer unless the section already inherits the same ones.</summary>
            internal void Write(IReadOnlyList<WordSection> sections, int pageIndex, bool sourcePageSizeApplied, PdfWordExportOptions options,
                ImportNavigationMap navigation, double typographyScale) {
                RunningStory? story = _pages[pageIndex];
                if (_sectionPerPage) NumberPage(sections, story?.PageNumber);
                WordSection section = sections[0];
                if (story != null && sourcePageSizeApplied) {
                    foreach (WordSection part in sections) story.ApplyDistances(part);
                }
                if (!_differentEvenPages) {
                    if (_sectionPerPage ? story != null || _writtenSignatures[0] != null : story != null && _writtenSignatures[0] == null) WriteSide(story, evenPages: false);
                    return;
                }

                bool even = _nextPageNumber % 2 == 1;
                WriteSide(story, even);
                // Text that needs more pages than in the source also has a page on the other side.
                if (pageIndex + 1 < _pages.Length && _pages[pageIndex + 1] is { } next && (next.PageNumber?.Value ?? _nextPageNumber) % 2 == (even ? 1 : 0)) WriteSide(next, !even);

                void WriteSide(RunningStory? running, bool evenPages) {
                    string signature = running == null ? string.Empty
                        : running.Signature + "\u0001" + typographyScale.ToString("R", CultureInfo.InvariantCulture);
                    int side = evenPages ? 1 : 0;
                    if (string.Equals(signature, _writtenSignatures[side], StringComparison.Ordinal)) return;
                    _writtenSignatures[side] = signature;
                    // Reading the stories creates them, so a page without running text stops the inheritance.
                    WordHeader header = evenPages ? section.PageSetup.EvenPageHeader : section.PageSetup.Header;
                    WordFooter footer = evenPages ? section.PageSetup.EvenPageFooter : section.PageSetup.Footer;
                    running?.Write(section, header, footer, options, navigation, typographyScale);
                }
            }

            /// <summary>Restarts the numbering of the page when the printed number is not the one Word counts to.</summary>
            private void NumberPage(IReadOnlyList<WordSection> sections, (int Value, WordNumberFormat Format)? printed) {
                if (printed is { } number && (number.Value != _nextPageNumber || number.Format != _numberFormat)) {
                    sections[0].AddPageNumbering(number.Value == _nextPageNumber ? null : number.Value, number.Format);
                    // The other sections of the page count on in the same format, and the next page inherits it from the last one.
                    for (int index = 1; index < sections.Count; index++) sections[index].AddPageNumbering(null, number.Format);
                    _nextPageNumber = number.Value;
                    _numberFormat = number.Format;
                }
                _nextPageNumber++;
            }
        }

        private readonly record struct PageNumberText(int Start, int Length, string Template, string? Separator, string Text, int Offset, WordNumberFormat Format);

        private sealed class RunningStory {
            private readonly PdfCore.PdfLogicalPage _page;
            private readonly List<List<PdfCore.PdfLogicalTextBlock>> _header;
            private readonly List<List<PdfCore.PdfLogicalTextBlock>> _footer;
            private readonly Dictionary<PdfCore.PdfLogicalTextBlock, List<PageNumberText>> _candidates = new();
            private readonly Dictionary<PdfCore.PdfLogicalTextBlock, PageNumberText> _pageNumbers = new();
            private readonly Dictionary<PdfCore.PdfLogicalTextBlock, IReadOnlyList<PdfCore.PdfLogicalInlineSegment>> _linkedText = new();
            private readonly Dictionary<PdfCore.PdfLogicalTextBlock, List<(string Text, string Target)>> _linkTargets = new();
            private readonly HashSet<PdfCore.PdfLogicalLinkAnnotation> _links = new();
            private readonly int _ordinal;
            private readonly int _pageCount;

            internal RunningStory(PdfCore.PdfLogicalPage page, PdfCore.PdfLogicalRunningText text, int ordinal, int pageCount, bool canRestartNumbering) {
                _page = page;
                _ordinal = ordinal;
                _pageCount = pageCount;
                _header = GroupRows(text.Header);
                _footer = GroupRows(text.Footer);
                ArtifactSpanCount = text.ArtifactSpanCount;
                foreach (PdfCore.PdfLogicalTextBlock block in Blocks()) _candidates[block] = FindPageNumbers(block.Text, ordinal, pageCount, canRestartNumbering);
            }

            internal int ArtifactSpanCount { get; }
            /// <summary>The links drawn over the header and footer text.</summary>
            internal IReadOnlyCollection<PdfCore.PdfLogicalLinkAnnotation> Links => _links;
            internal string Signature { get; private set; } = string.Empty;
            /// <summary>The number that the page prints as its own; null when it prints none.</summary>
            internal (int Value, WordNumberFormat Format)? PageNumber { get; private set; }

            internal void FindLinks(PdfWordExportOptions options, ImportNavigationMap navigation) {
                foreach (PdfCore.PdfLogicalTextBlock block in Blocks()) {
                    List<PdfCore.PdfLogicalInlineSegment> segments = SegmentImportableLinks(_page, new[] { block }, options, navigation, _links);
                    if (segments.TrueForAll(static segment => segment.Link == null)) continue;
                    _linkedText[block] = segments;
                    _linkTargets[block] = segments.Select(segment => (segment.Text,
                        segment.Link != null && TryResolveWordLinkTarget(segment.Link, options, navigation, out WordLinkTarget resolved)
                            ? resolved.Uri?.AbsoluteUri ?? "#" + resolved.Anchor
                            : string.Empty)).ToList();
                }
            }

            internal IEnumerable<(string Template, int Offset, WordNumberFormat Format)> PageNumberTemplates() =>
                _candidates.Values.SelectMany(static list => list).Select(static candidate => (candidate.Template, candidate.Offset, candidate.Format)).Distinct();

            /// <summary>A number becomes a page field when it follows the page count on more than one page, or is all a single page prints.</summary>
            internal void ChoosePageNumbers(Dictionary<(string Template, int Offset, WordNumberFormat Format), int> templates) {
                // The numbering that most pages follow comes first; a stray number can follow another page by chance.
                int Pages(PageNumberText candidate) => templates[(candidate.Template, candidate.Offset, candidate.Format)];
                foreach (KeyValuePair<PdfCore.PdfLogicalTextBlock, List<PageNumberText>> pair in _candidates.OrderByDescending(pair => pair.Value.Select(Pages).DefaultIfEmpty().Max())) {
                    foreach (PageNumberText candidate in pair.Value.OrderByDescending(Pages)) {
                        if (Pages(candidate) < 2 &&
                            !(_pageCount == 1 && candidate.Offset == 0 && SinglePageNumberPattern.IsMatch(pair.Key.Text.Trim()))) continue;
                        (int Value, WordNumberFormat Format) number = (_ordinal + candidate.Offset, candidate.Format);
                        // A page has one number; another one that also counts on stays text.
                        if (PageNumber is { } chosen && chosen != number) continue;
                        PageNumber = number;
                        _pageNumbers[pair.Key] = candidate;
                        break;
                    }
                }
                Signature = Describe(_header) + "\u0001" + Describe(_footer);
            }

            internal void ApplyDistances(WordSection section) {
                PdfCore.PdfPageBox? box = _page.Geometry.EffectiveBox;
                double bottom = box?.Bottom ?? 0D;
                double height = box?.Height ?? _page.Height;
                double scale = _page.UserUnit.GetValueOrDefault(1D);
                if (_header.Count > 0) {
                    section.PageSetup.Margins.HeaderDistance = Distance(height - _header[0].Max(block => block.BaselineY - bottom + block.FontSize * 0.9D));
                }
                if (_footer.Count > 0) {
                    section.PageSetup.Margins.FooterDistance = Distance(_footer[_footer.Count - 1].Min(block => block.BaselineY - bottom - block.FontSize * 0.25D));
                }

                OfficeLength Distance(double value) => OfficeLength.Points(Math.Round(Math.Max(0D, Math.Min(144D, value * scale)), 1));
            }

            internal void Write(WordSection section, WordHeader header, WordFooter footer, PdfWordExportOptions options,
                ImportNavigationMap navigation, double typographyScale) {
                var reported = new HashSet<PdfCore.PdfLogicalLinkAnnotation>();
                double pageWidth = section.PageSetup.Size.Width?.ToPoints() ?? 612D;
                double left = section.PageSetup.Margins.Left?.ToPoints() ?? 72D;
                double right = section.PageSetup.Margins.Right?.ToPoints() ?? 72D;
                foreach (List<PdfCore.PdfLogicalTextBlock> row in _header) WriteRow(header.AddParagraph(), row);
                foreach (List<PdfCore.PdfLogicalTextBlock> row in _footer) WriteRow(footer.AddParagraph(), row);

                // Readers that do not lay out pages show the stored field result.
                void StoreFieldResults(string printedNumber) {
                    foreach (WordField field in header.Fields.Concat(footer.Fields)) {
                        if (field.FieldType == WordFieldType.Page) field.Text = printedNumber;
                        else if (field.FieldType == WordFieldType.NumPages) field.Text = _pageCount.ToString(CultureInfo.InvariantCulture);
                    }
                }

                void WriteRow(WordParagraph paragraph, List<PdfCore.PdfLogicalTextBlock> row) {
                    ApplyCompactSpacing(paragraph);
                    if (row.Count == 1) {
                        OfficeAlignment alignment = AlignmentOf(row[0]);
                        if (alignment != OfficeAlignment.Left) paragraph.Alignment = alignment;
                        WriteBlock(paragraph, row[0], options, navigation, typographyScale, reported, StoreFieldResults);
                        return;
                    }

                    var alignments = row.Select(AlignmentOf).ToArray();
                    if (alignments.Contains(OfficeAlignment.Center)) paragraph.AddTabStop(OfficeLength.Points(pageWidth / 2D - left), WordTabAlignment.Center);
                    if (alignments.Contains(OfficeAlignment.Right)) paragraph.AddTabStop(OfficeLength.Points(pageWidth - left - right), WordTabAlignment.Right);
                    for (int index = 0; index < row.Count; index++) {
                        if (index > 0 && alignments[index] == alignments[index - 1]) paragraph.AddText(" ");
                        else if (alignments[index] != OfficeAlignment.Left) paragraph.AddText("\t");
                        WriteBlock(paragraph, row[index], options, navigation, typographyScale, reported, StoreFieldResults);
                    }
                }
            }

            private IEnumerable<PdfCore.PdfLogicalTextBlock> Blocks() => _header.Concat(_footer).SelectMany(static row => row);

            private string Describe(List<List<PdfCore.PdfLogicalTextBlock>> rows) =>
                string.Join("\n", rows.Select(row => string.Join("\t", row.Select(block =>
                    ((int)AlignmentOf(block)).ToString(CultureInfo.InvariantCulture) + ":" +
                    Math.Round(block.FontSize, 1).ToString(CultureInfo.InvariantCulture) + ":" + DescribeFormatting(block) + ":" +
                    DescribeLinks(block) + ":" +
                    (_pageNumbers.TryGetValue(block, out PageNumberText number) ? number.Template : block.Text)))));

            // The words under each link, with the page number left out because it differs from page to page.
            private string DescribeLinks(PdfCore.PdfLogicalTextBlock block) {
                if (!_linkTargets.TryGetValue(block, out List<(string Text, string Target)>? pieces)) return string.Empty;
                bool numbered = _pageNumbers.TryGetValue(block, out PageNumberText number);
                var description = new StringBuilder();
                string? previous = null;
                int position = 0;
                foreach ((string text, string target) in pieces) {
                    if (target != previous) description.Append('\u0004').Append(target).Append('\u0005');
                    previous = target;
                    for (int index = 0; index < text.Length; index++, position++) {
                        if (!numbered || position < number.Start || position >= number.Start + number.Length) description.Append(text[index]);
                        else if (position == number.Start) description.Append('\u0002');
                    }
                }
                return description.ToString();
            }

            // Page numbers change the length of the text from page to page, so only the order of the formats counts.
            private static string DescribeFormatting(PdfCore.PdfLogicalTextBlock block) {
                var formats = new List<string>();
                foreach (PdfCore.PdfLogicalTextRun run in block.Runs) {
                    if (string.IsNullOrWhiteSpace(run.Text)) continue;
                    string format = string.Join(",", run.Bold ? "b" : string.Empty, run.Italic ? "i" : string.Empty,
                        Math.Round(run.FontSize, 1).ToString(CultureInfo.InvariantCulture), run.Color?.ToString() ?? string.Empty,
                        PdfCore.PdfFontFamilyNames.ToFamilyName(run.BaseFont) ?? string.Empty);
                    if (formats.Count == 0 || formats[formats.Count - 1] != format) formats.Add(format);
                }
                return string.Join(";", formats);
            }

            private OfficeAlignment AlignmentOf(PdfCore.PdfLogicalTextBlock block) {
                PdfCore.PdfPageBox? box = _page.Geometry.EffectiveBox;
                double width = box?.Width ?? _page.Width;
                double center = (box?.Left ?? 0D) + width / 2D;
                if (Math.Abs((block.XStart + block.XEnd) / 2D - center) <= Math.Max(4D, width * 0.015D)) return OfficeAlignment.Center;
                return block.XStart > center ? OfficeAlignment.Right : OfficeAlignment.Left;
            }

            private void WriteBlock(WordParagraph paragraph, PdfCore.PdfLogicalTextBlock block, PdfWordExportOptions options,
                ImportNavigationMap navigation, double typographyScale, HashSet<PdfCore.PdfLogicalLinkAnnotation> reported, Action<string> storeFieldResults) {
                bool linked = _linkedText.TryGetValue(block, out IReadOnlyList<PdfCore.PdfLogicalInlineSegment>? segments);
                if (!_pageNumbers.TryGetValue(block, out PageNumberText number)) {
                    if (!linked) {
                        AppendStyledRuns(paragraph, block.Runs, block.Text, block.FontSize, typographyScale);
                        return;
                    }
                    foreach (PdfCore.PdfLogicalInlineSegment segment in segments!) WriteSegment(segment);
                    return;
                }
                segments ??= block.Runs.Select(static run => new PdfCore.PdfLogicalInlineSegment(run.Text, run, null)).ToArray();

                int position = 0;
                bool written = false;
                foreach (PdfCore.PdfLogicalInlineSegment segment in segments) {
                    int end = position + segment.Text.Length;
                    string before = Slice(position, Math.Min(end, number.Start));
                    string after = Slice(Math.Max(position, number.Start + number.Length), end);
                    if (before.Length > 0) WriteSegment(new PdfCore.PdfLogicalInlineSegment(before, segment.Run, segment.Link));
                    if (!written && end > number.Start) {
                        written = true;
                        OfficeXmlNode last = paragraph.ParagraphNode.LastChild;
                        WordParagraph field = segment.Run == null ? paragraph.AddText(string.Empty)
                            : AppendStyledRun(paragraph, string.Empty, segment.Run, block.FontSize, typographyScale);
                        field.AddPageNumber(new WordPageNumberOptions {
                            IncludeTotalPages = number.Separator != null,
                            Separator = number.Separator ?? string.Empty
                        });
                        // Before the field moves into a hyperlink, where the header's field list does not reach it.
                        storeFieldResults(number.Text);
                        if (segment.Link != null && TryResolveWordLinkTarget(segment.Link, options, navigation, out WordLinkTarget target)) {
                            LinkContentAfter(last, segment.Link, target);
                        }
                    }
                    if (after.Length > 0) WriteSegment(new PdfCore.PdfLogicalInlineSegment(after, segment.Run, segment.Link));
                    position = end;

                    string Slice(int from, int to) => to > from ? segment.Text.Substring(from - position, to - from) : string.Empty;
                }

                void LinkContentAfter(OfficeXmlNode last, PdfCore.PdfLogicalLinkAnnotation link, WordLinkTarget target) {
                    var content = new List<OfficeXmlNode>();
                    for (OfficeXmlNode node = last.Exists ? last.NextSibling : paragraph.ParagraphNode.FirstChild; node.Exists; node = node.NextSibling) content.Add(node);
                    string tooltip = LinkTooltip(link, target);
                    if (target.IsUri) WordHyperlink.AddHyperlinkContent(paragraph, content, target.Uri!, addStyle: true, tooltip: tooltip, moveContent: true);
                    else WordHyperlink.AddHyperlinkContent(paragraph, content, target.Anchor!, addStyle: true, tooltip: tooltip, moveContent: true);
                    if (reported.Add(link)) ReportReconstructedLink(link, target, block.Text.Substring(number.Start, number.Length), options);
                }

                void WriteSegment(PdfCore.PdfLogicalInlineSegment segment) =>
                    AddInlineSegment(paragraph, segment, block.FontSize, options, navigation, typographyScale, reported);
            }

            private static List<PageNumberText> FindPageNumbers(string text, int ordinal, int pageCount, bool canRestartNumbering) {
                var result = new List<PageNumberText>();
                foreach (Match match in NumberPattern.Matches(text)) {
                    if (!int.TryParse(match.Value, NumberStyles.None, CultureInfo.InvariantCulture, out int value) || match.Value[0] == '0' ||
                        value != ordinal && (!canRestartNumbering || value > short.MaxValue)) continue;
                    int end = match.Index + match.Length;
                    string? separator = null;
                    Match total = PageTotalPattern.Match(text.Substring(end));
                    if (total.Success && int.TryParse(total.Groups["total"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int count) && count == pageCount) {
                        separator = total.Groups["separator"].Value;
                        end += total.Length;
                    }
                    result.Add(new PageNumberText(match.Index, end - match.Index,
                        text.Substring(0, match.Index) + "\u0002" + (separator == null ? string.Empty : separator + "\u0003") + text.Substring(end), separator,
                        match.Value, value - ordinal, WordNumberFormat.Decimal));
                }
                if (!canRestartNumbering) return result;
                foreach (Match match in RomanPattern.Matches(text)) {
                    if (match.Length == 0) continue;
                    result.Add(new PageNumberText(match.Index, match.Length, text.Substring(0, match.Index) + "\u0002" + text.Substring(match.Index + match.Length), null,
                        match.Value, ReadRoman(match.Value) - ordinal, char.IsLower(match.Value[0]) ? WordNumberFormat.LowerRoman : WordNumberFormat.UpperRoman));
                }
                return result;
            }

            private static int ReadRoman(string text) {
                int total = 0, previous = 0;
                for (int index = text.Length - 1; index >= 0; index--) {
                    int value = char.ToLowerInvariant(text[index]) switch { 'i' => 1, 'v' => 5, 'x' => 10, 'l' => 50, _ => 100 };
                    total += value < previous ? -value : value;
                    previous = Math.Max(previous, value);
                }
                return total;
            }

            private static List<List<PdfCore.PdfLogicalTextBlock>> GroupRows(List<PdfCore.PdfLogicalTextBlock> blocks) {
                var rows = new List<List<PdfCore.PdfLogicalTextBlock>>();
                foreach (PdfCore.PdfLogicalTextBlock block in blocks.OrderByDescending(static block => block.BaselineY)) {
                    List<PdfCore.PdfLogicalTextBlock>? last = rows.Count == 0 ? null : rows[rows.Count - 1];
                    if (last != null && last[0].BaselineY - block.BaselineY <= RunningTextRowTolerancePoints) last.Add(block);
                    else rows.Add(new List<PdfCore.PdfLogicalTextBlock> { block });
                }
                foreach (List<PdfCore.PdfLogicalTextBlock> row in rows) row.Sort(static (first, second) => first.XStart.CompareTo(second.XStart));
                return rows;
            }
        }
    }
}
