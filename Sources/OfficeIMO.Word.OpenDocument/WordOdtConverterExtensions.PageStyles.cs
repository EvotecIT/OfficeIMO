using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using System.Globalization;
using System.Xml.Linq;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>
    /// The page styles that the blocks of an ODT body switch to. Word keeps them as sections. A page style that hands over
    /// to another one after its page becomes a section with a different first page.
    /// </summary>
    private sealed class OdtPageStyles {
        internal readonly record struct Start(OdtPageLayout First, OdtPageLayout? Following, int? PageNumber) {
            /// <summary>The page style of all pages but the first one.</summary>
            internal OdtPageLayout Main => Following ?? First;
        }

        internal readonly record struct Story(OdtHeaderFooter? Content, OfficeHeaderFooterKind Kind, bool IsHeader, OdtPageLayout Layout);

        private readonly OdtDocument _document;
        private readonly IReadOnlyDictionary<string, OdtPageLayout> _layouts;
        private readonly Dictionary<XElement, Start> _starts = new();
        private readonly OdtPageLayout? _withoutStories;

        internal OdtPageStyles(OdtDocument document) {
            _document = document;
            _layouts = OdtPageLayout.Index(document);
            bool first = true, hasStated = false;
            var initial = FindLayout("Standard");
            if (initial == null) {
                // Resolving the default can repair a master missing its page layout properties.
                initial = document.PageLayout;
                _layouts = OdtPageLayout.Index(document);
            }
            Initial = CreateStart(initial, null);
            // A page style that is only there for notes does not give the text its header.
            if (Initial.First.MasterPageName is { } usual && document.GetExistingXml("styles.xml")?.Descendants(OdfNamespaces.Text + "notes-configuration")
                .Any(notes => (string?)notes.Attribute(OdfNamespaces.Text + "master-page-name") == usual) == true) _withoutStories = Initial.First;
            foreach (OdtContentBlock block in document.EnumerateStoryBlocks(document.TextBody)) {
                XElement element = block.Paragraph?.Element ?? block.Table!.Element;
                Start? start = ReadStart(element, block.Paragraph != null ? OdfStyleFamily.Paragraph : OdfStyleFamily.Table);
                hasStated |= start != null;
                if (first) Initial = start ?? Initial;
                else if (start != null) _starts[OdtDocument.SourceOf(element)] = start.Value;
                first = false;
            }
            // The text uses that page style after all.
            if (hasStated && _starts.Values.Prepend(Initial).Any(start => start.First == _withoutStories || start.Main == _withoutStories)) _withoutStories = null;
            Layouts = _starts.Values.Prepend(Initial).SelectMany(item => new[] { item.First, item.Main }).Distinct().ToList();
            HasLeftPages = Layouts.Any(layout => layout.LeftHeader != null || layout.LeftFooter != null);
        }

        internal Start Initial { get; }
        /// <summary>Every page style in use, once.</summary>
        internal IReadOnlyList<OdtPageLayout> Layouts { get; }
        /// <summary>Whether left pages differ anywhere. Word switches this on for the whole document.</summary>
        internal bool HasLeftPages { get; }

        /// <summary>The page style that starts at a block after the first one.</summary>
        internal Start? StartsAt(XElement block) => _starts.TryGetValue(OdtDocument.SourceOf(block), out Start start) ? start : null;

        /// <summary>The headers and footers as often as Word needs them. Sections with the same page style share theirs.</summary>
        internal IEnumerable<OdtHeaderFooter> StoriesToWrite() => _starts.Values.Prepend(Initial).GroupBy(start => start.First).Select(group => group.First())
            .SelectMany(Stories).Where(story => story.Content != null).Select(story => story.Content!);

        /// <summary>The headers and footers in use, once each.</summary>
        internal IEnumerable<OdtHeaderFooter> EnumerateHeadersAndFooters() => StoriesToWrite()
            .GroupBy(story => story.Element).Select(group => group.First());

        /// <summary>The headers and footers a Word section needs for a page style. An empty one hides that of other pages.</summary>
        internal IEnumerable<Story> Stories(Start start) {
            OdtPageLayout main = start.Main, first = start.First;
            foreach (bool header in new[] { true, false }) {
                OdtHeaderFooter? usual = Usual(main, header);
                yield return new(usual, OfficeHeaderFooterKind.Default, header, main);
                if (HasFirstPage(start)) yield return new((header ? first.FirstHeader : first.FirstFooter) ?? Usual(first, header), OfficeHeaderFooterKind.First, header, first);
                if (HasLeftPages) yield return new((header ? main.LeftHeader : main.LeftFooter) ?? usual, OfficeHeaderFooterKind.Even, header, main);
            }

            OdtHeaderFooter? Usual(OdtPageLayout layout, bool header) =>
                layout == _withoutStories ? null : header ? layout.HasHeader ? layout.Header : null : layout.HasFooter ? layout.Footer : null;
        }

        internal static bool HasFirstPage(Start start) => start.Following != null || start.First.FirstHeader != null || start.First.FirstFooter != null;

        private Start? ReadStart(XElement block, OdfStyleFamily family) {
            string? name = (string?)block.Attribute((family == OdfStyleFamily.Table ? OdfNamespaces.Table : OdfNamespaces.Text) + "style-name");
            OdfStyle? style = string.IsNullOrEmpty(name) ? null : _document.Styles.FindInPart(family, name!, _document.GetPartPath(block));
            if (style == null) return null;
            string? master = null, number = null;
            foreach (XElement candidate in _document.Styles.Resolve(style).Select(item => item.Element)) {
                master ??= (string?)candidate.Attribute(OdfNamespaces.Style + "master-page-name");
                number ??= (string?)candidate.Element(OdfNamespaces.Style + OdfStyleRepository.FamilyToken(family) + "-properties")?.Attribute(OdfNamespaces.Style + "page-number");
            }
            return string.IsNullOrEmpty(master) || FindLayout(master!) is not { } layout ? null
                : CreateStart(layout, int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out int value) && value > 0 ? value : null);
        }

        private Start CreateStart(OdtPageLayout layout, int? number) {
            OdtPageLayout? following = layout.FollowingMasterPageName is { Length: > 0 } name && name != layout.MasterPageName ? FindLayout(name) : null;
            return new(layout, following, number);
        }

        /// <summary>Whether the second page style hands over to another one, which a Word section cannot do.</summary>
        internal bool ChangesAgain(Start start) => start.Following?.FollowingMasterPageName is { Length: > 0 } name &&
            name != start.Following.MasterPageName && FindLayout(name) != null;

        private OdtPageLayout? FindLayout(string name) {
            _layouts.TryGetValue(name, out OdtPageLayout? layout);
            return layout;
        }
    }

    /// <summary>Starts a Word section where the ODT changes its page style.</summary>
    private static bool StartPageStyle(OdtContentBlock block, OdtImportContext context) {
        if (context.PageStyles.StartsAt(block.Paragraph?.Element ?? block.Table!.Element) is not { } start) return false;
        WordSection ending = context.PageSections[context.PageSections.Count - 1].Section;
        WordSection section = context.Target.AddSection(WordSectionBreakType.NextPage);
        EndSectionInLastParagraph(ending);
        context.PageSections.Add((section, start));
        context.TextWidth = TextWidthOf(start.Main);
        return true;
    }

    /// <summary>
    /// Word ends a section in a paragraph. The last one of the text takes that part, so that no empty line is added.
    /// After a table the line is needed and made as low as possible.
    /// </summary>
    private static void EndSectionInLastParagraph(WordSection section) {
        OfficeXmlNode boundary = section.SectionNode, paragraph = boundary.Parent.Parent, last = paragraph.PreviousSibling;
        if (last.Is(WordXml.W, "p") && !last.WChild("pPr").WChild("sectPr").Exists) {
            OfficeXmlNode properties = last.WChild("pPr");
            if (!properties.Exists) properties = last.InsertBefore(last.CreateElement(WordXml.W, "pPr"), last.FirstChild);
            boundary.Remove();
            properties.Append(boundary);
            paragraph.Remove();
            return;
        }
        OfficeXmlNode spacing = boundary.Parent.InsertBefore(boundary.CreateElement(WordXml.W, "spacing"), boundary);
        foreach ((string name, string value) in new[] { ("before", "0"), ("after", "0"), ("line", "20"), ("lineRule", "exact") })
            spacing.SetAttribute(WordXml.W, name, value);
    }

    private static double TextWidthOf(OdtPageLayout layout) =>
        Math.Max(72D, (layout.Width - layout.MarginLeft - layout.MarginRight).ToPoints() - BorderInset(layout, "left") - BorderInset(layout, "right"));

    /// <summary>The space that a page border and its padding take from the text.</summary>
    private static double BorderInset(OdtPageLayout layout, string side) {
        (OfficeBorderSide? line, double padding) = layout.ReadBorder(side);
        return padding + (line?.Width.ToPoints() ?? 0D);
    }

    private static bool HaveSamePaper(OdtPageLayout first, OdtPageLayout second) {
        double[] one = Measure(first), other = Measure(second);
        return !one.Where((points, index) => Math.Abs(points - other[index]) > 0.5D).Any();

        static double[] Measure(OdtPageLayout layout) => new[] { layout.Width, layout.Height, layout.MarginTop, layout.MarginRight, layout.MarginBottom, layout.MarginLeft }
            .Select(static length => length.ToPoints()).ToArray();
    }

    /// <summary>Writes the page measurements, headers and footers of every section. Returns the number of images that were left out of repeated stories.</summary>
    private static int ApplyPageStyles(OdtImportContext context, bool writesStories, out int unsupportedMeasurements) {
        unsupportedMeasurements = context.PageStyles.Layouts.Sum(layout => layout.CountUnreadableLengths());
        int skippedImages = 0;
        var written = new HashSet<XElement>();
        var sections = new List<(WordSection Section, OdtPageStyles.Start Start)>();
        foreach ((WordSection section, OdtPageStyles.Start start) in context.PageSections) {
            unsupportedMeasurements += ApplyOdtPageLayout(start, section);
            if (!HaveSamePaper(start.First, start.Main) || context.PageStyles.ChangesAgain(start)) unsupportedMeasurements++;
            if (start.PageNumber is int number) section.PageNumberSettings.StartNumber = number;
            if (!writesStories) continue;
            WordSection? same = sections.FirstOrDefault(item => item.Start.First == start.First).Section;
            if (same != null) {
                ShareHeadersAndFooters(same, section);
                continue;
            }
            sections.Add((section, start));
            context.TextWidth = TextWidthOf(start.Main);
            // Create the default stories before the first-page and even-page variants.
            _ = section.PageSetup.Header;
            if (OdtPageStyles.HasFirstPage(start)) section.PageSetup.DifferentFirstPage = true;
            if (context.PageStyles.HasLeftPages) section.PageSetup.DifferentOddAndEvenPages = true;
            foreach (OdtPageStyles.Story story in context.PageStyles.Stories(start)) {
                WordHeaderFooter destination = story.IsHeader
                    ? section.PageSetup.GetOrCreateHeader(story.Kind)
                    : section.PageSetup.GetOrCreateFooter(story.Kind);
                if (story.Content?.IsDisplayed != true) continue;
                if (written.Add(story.Content.Element)) CopyBlocks(story.Content.Element, OdtWordTarget.For(destination), context);
                else skippedImages += CopyRepeatedHeaderFooter(story.Content, destination, context);
                ApplyStoryBorders(story, destination, context);
            }
        }
        return skippedImages;
    }

    /// <summary>Fills the pages. Word has one color for all of them, so page styles that differ take that of the first one that goes on.</summary>
    private static void ApplyPageFill(OdtImportContext context) {
        List<OdfColor?> fills = context.PageSections.Select(static item => item.Start.Main.ReadFill()).ToList();
        if (context.PageSections.Any(item => !Equals(item.Start.First.ReadFill(), fills[0]) || !Equals(item.Start.Main.ReadFill(), fills[0]))) context.UnsupportedMeasurements++;
        if (fills.Count == 0 || fills[0] is not { } fill) return;
        OfficeColor color = (OfficeColor)fill;
        context.Target.Settings.BackgroundColor = color;
        // Text without a color of its own is light on a dark page.
        if (0.299D * color.R + 0.587D * color.G + 0.114D * color.B >= 80D) return;
        OfficeXmlNode run = WordRunFormatting.GetStylesRoot(context.Target).WChild("docDefaults").WChild("rPrDefault").WChild("rPr");
        if (run.Exists && !run.WChild("color").Exists) WordXmlEdits.ReplaceChild(run, "color", WRPrView.Order, "FFFFFF");
        // Text that stands on another fill takes its color from that one.
        foreach (OfficeXmlNode story in context.Target.HeaderFooterRootNodes().Prepend(context.Target.BodyNode()))
            foreach (OfficeXmlNode textRun in story.Descendants(WordXml.W, "r").ToList())
                if (!textRun.WChild("rPr").WChild("color").Exists && StandsOnFill(textRun))
                    WordXmlEdits.ReplaceChild(textRun.GetOrPrependChild(WordXml.W, "rPr"), "color", WRPrView.Order, "auto");
    }

    private static bool StandsOnFill(OfficeXmlNode run) => run.Ancestors().Any(ancestor =>
        ancestor.IsW("p") ? HasFill(ancestor.WChild("pPr").WChild("shd")) :
        ancestor.IsW("tc") ? HasFill(ancestor.WChild("tcPr").WChild("shd")) :
        ancestor.Is(WordXml.Wps, "wsp") && ancestor.Child(WordXml.Wps, "spPr").Child(WordXml.A, "solidFill").Exists);

    private static bool HasFill(OfficeXmlNode shading) => shading.WAttr("fill") is { } fill && fill != "auto";

    /// <summary>Draws the lines around a header or footer area at its first and last paragraph or table row, as Word has no such area.</summary>
    private static void ApplyStoryBorders(OdtPageStyles.Story story, WordHeaderFooter target, OdtImportContext context) {
        const int W = WordXml.W;
        foreach (string side in new[] { "top", "bottom" }) {
            if (story.Layout.ReadStoryBorder(story.IsHeader, side) is not { } border) continue;
            List<OfficeXmlNode> blocks = WordConverterNodes.Node(target).Elements().Where(static node => node.Is(WordXml.W, "p") || node.Is(WordXml.W, "tbl")).ToList();
            if (blocks.Count == 0) continue;
            OfficeXmlNode block = side == "top" ? blocks[0] : blocks[blocks.Count - 1];
            if (block.Is(W, "p")) {
                OfficeXmlNode properties = block.GetOrPrependChild(W, "pPr");
                OfficeXmlNode lines = properties.WChild("pBdr");
                if (lines.WChild(side).Exists || context.PropertiesOfStyle(properties.WChild("pStyle").WVal()).WChild("pBdr").WChild(side).Exists) continue;
                if (lines.IsNone) lines = WordXmlEdits.ReplaceChild(properties, "pBdr", WPPrView.Order);
                OfficeXmlNode line = lines.CreateElement(W, side);
                // The order in the list is top, left, bottom, right.
                OfficeXmlNode after = side == "top" ? lines.FirstChild : lines.WChild("right");
                if (after.IsNone) line = lines.Append(line);
                else line = lines.InsertBefore(line, after);
                WriteWordBorder(line, border.Line, border.Padding);
            } else {
                List<OfficeXmlNode> rows = block.Elements(W, "tr").ToList();
                if (rows.Count == 0) continue;
                foreach (OfficeXmlNode cell in (side == "top" ? rows[0] : rows[rows.Count - 1]).Elements(W, "tc").ToList()) {
                    OfficeXmlNode properties = cell.GetOrPrependChild(W, "tcPr"), lines = properties.WChild("tcBorders");
                    if (lines.WChild(side).Exists) continue;
                    if (lines.IsNone) lines = WordXmlEdits.ReplaceChild(properties, "tcBorders", WTcPrView.Order);
                    OfficeXmlNode line = lines.CreateElement(W, side);
                    OfficeXmlNode after = side == "top" ? lines.FirstChild : lines.WChild("right");
                    if (after.IsNone) line = lines.Append(line);
                    else line = lines.InsertBefore(line, after);
                    WriteWordBorder(line, border.Line, 0D);
                }
            }
        }
    }

    /// <summary>Lets a section show the headers and footers that an earlier one already has.</summary>
    private static void ShareHeadersAndFooters(WordSection source, WordSection target) {
        OfficeXmlNode from = source.SectionNode, to = target.SectionNode, first = to.FirstChild;
        foreach (string name in new[] { "headerReference", "footerReference" })
            foreach (OfficeXmlNode reference in from.Elements(WordXml.W, name).ToList()) to.InsertBefore(reference.Clone(preserveMarkup: true), first);
        if (from.WChild("titlePg").Exists) target.EnsureSectionChild("titlePg");
    }
}
