using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf.Word;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfTableOfContentsReadbackTests {
    private static readonly (string Title, int Level)[] NestedSections = {
        ("Overview", 1),
        ("Scope", 2),
        ("Audience", 2),
        ("Findings", 1),
        ("Next steps", 1)
    };

    [Theory]
    [InlineData(PdfComplianceProfile.PdfUa1)]
    [InlineData(PdfComplianceProfile.PdfUa2)]
    public void TaggedContents_UseTocStructureWithArtifactLeaders(PdfComplianceProfile profile) {
        byte[] bytes = CreateContents(Options(profile), NestedSections, startOnNewPage: true);

        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfDocument.Load(bytes).Inspect().TaggedContent);
        var byObject = tagged.StructureElements.ToDictionary(static element => element.ObjectNumber);
        IEnumerable<PdfStructureElementInfo> Children(PdfStructureElementInfo element, string type) =>
            element.ChildElementObjectNumbers.Select(number => byObject[number]).Where(child => child.StructureType == type);

        PdfStructureElementInfo root = Assert.Single(tagged.StructureElements, element => element.StructureType == "TOC" &&
            byObject[element.ParentObjectNumber!.Value].StructureType != "TOCI");
        PdfStructureElementInfo[] items = Children(root, "TOCI").ToArray();
        Assert.Equal(3, items.Length);
        PdfStructureElementInfo nested = Assert.Single(Children(items[0], "TOC"));
        Assert.Equal(2, Children(nested, "TOCI").Count());
        Assert.Empty(Children(items[1], "TOC"));
        foreach (PdfStructureElementInfo item in tagged.StructureElements.Where(static element => element.StructureType == "TOCI")) {
            PdfStructureElementInfo reference = Assert.Single(Children(item, "Reference"));
            PdfStructureElementInfo link = Assert.Single(Children(reference, "Link"));
            Assert.True(link.ObjectReferenceCount > 0);
        }

        PdfTextSpan[] leaders = PdfDocument.Load(bytes, new PdfLoadOptions { IncludeArtifactText = true }).Read().Pages[0].TextBlocks
            .SelectMany(static block => block.Spans)
            .Where(static span => span.Text.Trim().Length >= 3 && span.Text.Trim().All(static ch => ch == '.'))
            .ToArray();
        Assert.NotEmpty(leaders);
        Assert.All(leaders, static span => Assert.True(span.IsArtifactContent));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NestedContents_ReadAsOneListOfLinkedEntries(bool tagged) {
        byte[] bytes = CreateContents(Options(tagged), NestedSections, startOnNewPage: true);

        PdfDocumentReadResult read = PdfDocument.Load(bytes).Read();
        PdfLogicalPage contents = read.Pages[0];
        PdfLogicalListItem[] entries = contents.ListItems.Where(static item => item.IsContentsEntry).ToArray();

        Assert.Empty(contents.Tables);
        Assert.DoesNotContain(contents.Paragraphs, static paragraph => paragraph.Text.Contains("Overview", StringComparison.Ordinal));
        Assert.Equal(NestedSections.Select(static section => section.Title), entries.Select(static entry => entry.Text));
        Assert.Equal(new[] { 1, 2, 2, 1, 1 }, entries.Select(static entry => entry.Level));
        Assert.Equal(new[] { "2", "3", "4", "5", "6" }, entries.Select(static entry => entry.TargetPageLabel));
        Assert.All(entries, static entry => Assert.StartsWith("section-", entry.Link?.DestinationName, StringComparison.Ordinal));

        string[] markdown = contents.ExtractMarkdown().Split('\n')
            .Select(static line => line.TrimEnd('\r'))
            .Where(static line => line.TrimStart().StartsWith("- ", StringComparison.Ordinal)).ToArray();
        Assert.Equal(5, markdown.Length);
        Assert.Matches(@"^- \[Overview\]\(#section-[^)]+\) — 2$", markdown[0]);
        Assert.Matches(@"^  - \[Scope\]\(#section-[^)]+\) — 3$", markdown[1]);
        Assert.Matches(@"^- \[Next steps\]\(#section-[^)]+\) — 6$", markdown[4]);
    }

    [Fact]
    public void TaggedAndUntaggedContents_ReadToTheSameEntries() {
        static (string, int, string?, string?)[] Read(bool tagged) => PdfDocument.Load(CreateContents(Options(tagged), NestedSections, startOnNewPage: true))
            .Read().Pages[0].ListItems.Where(static item => item.IsContentsEntry)
            .Select(static item => (item.Text, item.Level, item.TargetPageLabel, item.Link?.DestinationName)).ToArray();

        Assert.Equal(Read(tagged: true), Read(tagged: false));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ContentsTitles_KeepPunctuationThatIsNotTheLeader(bool tagged) {
        (string, int)[] sections = { ("Past ... Present", 1), ("Wait … what", 1), ("Release 2", 1) };
        PdfLogicalListItem[] entries = PdfDocument.Load(CreateContents(Options(tagged), sections, startOnNewPage: true))
            .Read().Pages[0].ListItems.Where(static item => item.IsContentsEntry).ToArray();

        Assert.Equal(sections.Select(static section => section.Item1), entries.Select(static entry => entry.Text));
        Assert.Equal(new[] { "2", "3", "4" }, entries.Select(static entry => entry.TargetPageLabel));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ContentsTitles_KeepDotsAndNumbersAtTheirEnd(bool tagged) {
        // Without tagging a trailing ellipsis runs into the dot leader, so only the tagged case can keep it.
        (string, int)[] sections = tagged
            ? new[] { ("What next...", 1), ("Release...2026", 1), ("To be continued ...", 1), ("What next \u2026", 1) }
            : new[] { ("Release...2026", 1), ("Release 2", 1) };
        PdfLogicalListItem[] entries = PdfDocument.Load(CreateContents(Options(tagged), sections, startOnNewPage: true))
            .Read().Pages[0].ListItems.Where(static item => item.IsContentsEntry).ToArray();

        Assert.Equal(sections.Select(static section => section.Item1), entries.Select(static entry => entry.Text));
        Assert.Equal(Enumerable.Range(2, sections.Length).Select(static page => page.ToString(System.Globalization.CultureInfo.InvariantCulture)),
            entries.Select(static entry => entry.TargetPageLabel));
    }

    [Fact]
    public void UntaggedContentsInTwoColumns_KeepSubsectionLevelsInTheSecondColumn() {
        PdfDocument document = PdfDocument.Create(Options(tagged: false)).WithInfo(title: "Columns");
        document.Columns(columns => columns.TableOfContents(), new PdfMultiColumnOptions { ColumnCount = 2, Gap = global::OfficeIMO.OfficeLength.Points(24) });
        document.Section("Handbook", section => section.Paragraph("Handbook body."), new PdfSectionOptions { StartOnNewPage = true });
        for (int index = 1; index <= 9; index++) {
            string title = "Topic " + index;
            document.Section(title, section => section.Paragraph(title + " body."), new PdfSectionOptions { Level = 2, StartOnNewPage = true });
        }

        PdfLogicalListItem[] entries = PdfDocument.Load(document.ToBytes()).Read().Pages[0].ListItems
            .Where(static item => item.IsContentsEntry).ToArray();

        Assert.Equal(10, entries.Length);
        Assert.Equal(1, Assert.Single(entries, static entry => entry.Text == "Handbook").Level);
        Assert.All(entries.Where(static entry => entry.Text != "Handbook"), static entry => Assert.Equal(2, entry.Level));
    }

    [Fact]
    public void TaggedContents_SeparateThePageNumberWhenTheTitleNearlyFillsTheLine() {
        // Titles from comfortably short up to wrapping, so some leave only a narrow gap before the page number.
        string[] words = "Quarterly review of identity backup messaging endpoint and network findings with owners and dates".Split(' ');
        (string, int)[] sections = Enumerable.Range(8, words.Length - 7)
            .Select(count => (string.Join(" ", words.Take(count)) + (count % 2 == 0 ? " " + count : "..."), 1)).ToArray();
        PdfLogicalListItem[] entries = PdfDocument.Load(CreateContents(Options(tagged: true), sections, startOnNewPage: true))
            .Read().Pages[0].ListItems.Where(static item => item.IsContentsEntry).ToArray();

        Assert.Equal(sections.Select(static section => section.Item1), entries.Select(static entry => entry.Text));
        Assert.Equal(Enumerable.Range(2, sections.Length).Select(static page => page.ToString(System.Globalization.CultureInfo.InvariantCulture)),
            entries.Select(static entry => entry.TargetPageLabel));
    }

    [Fact]
    public void TaggedContents_KeepFormattedPageLabelsOutOfTheTitle() {
        (string, int)[] sections = { ("Overview", 1), ("Findings", 1) };
        var options = Options(tagged: true);
        PdfDocument document = PdfDocument.Create(options).WithInfo(title: "Contents readback")
            .TableOfContents(new PdfTableOfContentsOptions { PageNumberFormatter = page => "Page " + page });
        foreach ((string title, int level) in sections) {
            document.Section(title, section => section.Paragraph(title + " body."), new PdfSectionOptions { Level = level, StartOnNewPage = true });
        }

        PdfLogicalListItem[] entries = PdfDocument.Load(document.ToBytes()).Read().Pages[0].ListItems
            .Where(static item => item.IsContentsEntry).ToArray();

        Assert.Equal(new[] { "Overview", "Findings" }, entries.Select(static entry => entry.Text));
        Assert.Equal(new[] { "Page 2", "Page 3" }, entries.Select(static entry => entry.TargetPageLabel));
    }

    [Fact]
    public void UntaggedColumnsInOneTextRun_ReadAsLinesWithoutLosingEntries() {
        // Each row is one text operation spanning both columns. Where the columns share a source run neither entry
        // owns its text alone, so the lines stay as read; either way no title may be lost or merged with another.
        (string Title, string Page)[] expected = { ("Overview", "2"), ("Methods", "5"), ("Scope", "3"), ("Results", "6") };
        PdfLogicalPage page = PdfDocument.Load(BuildSharedRunContentsPdf()).Read().Pages[0];
        PdfLogicalListItem[] entries = page.ListItems.Where(static item => item.IsContentsEntry).ToArray();
        string lines = string.Join(" ", page.TextBlocks.Where(block => !entries.Any(entry => entry.Lines.Contains(block))).Select(static block => block.Text));

        Assert.All(entries, entry => Assert.Contains((entry.Text, entry.TargetPageLabel ?? string.Empty), expected));
        Assert.All(expected, item => Assert.True(entries.Any(entry => entry.Text == item.Title) || lines.Contains(item.Title, StringComparison.Ordinal)));
    }

    [Fact]
    public void UntaggedContentsWithoutLeaders_KeepNumberedTitles() {
        (string, int)[] sections = { ("Chapter 1", 1), ("Chapter 2", 1), ("Appendix IV", 1) };
        PdfLogicalPage page = PdfDocument.Load(CreateContents(Options(tagged: false), sections, startOnNewPage: true, PdfTabLeaderStyle.None))
            .Read().Pages[0];
        PdfLogicalListItem[] entries = page.ListItems.Where(static item => item.IsContentsEntry).ToArray();

        Assert.Empty(page.Tables);
        Assert.Equal(sections.Select(static section => section.Item1), entries.Select(static entry => entry.Text));
        Assert.Equal(new[] { "2", "3", "4" }, entries.Select(static entry => entry.TargetPageLabel));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ContentsContinuedWithSubsectionsOnly_KeepTheirLevel(bool tagged) {
        (string, int)[] sections = new[] { ("Handbook", 1) }
            .Concat(Enumerable.Range(1, 70).Select(static index => ("Topic " + index, 2))).ToArray();
        PdfDocumentReadResult read = PdfDocument.Load(CreateContents(Options(tagged), sections, startOnNewPage: false)).Read();
        PdfLogicalListItem[] second = read.Pages[1].ListItems.Where(static item => item.IsContentsEntry).ToArray();

        Assert.NotEmpty(second);
        Assert.All(second, static entry => Assert.Equal(2, entry.Level));
    }

    [Fact]
    public void UntaggedContentsInTwoColumns_KeepEachColumnsEntriesApart() {
        PdfDocument document = PdfDocument.Create(Options(tagged: false)).WithInfo(title: "Columns");
        document.Columns(columns => columns.TableOfContents(), new PdfMultiColumnOptions { ColumnCount = 2, Gap = global::OfficeIMO.OfficeLength.Points(24) });
        string[] titles = Enumerable.Range(1, 8).Select(static index => "Part " + (char)('A' + index - 1)).ToArray();
        foreach (string title in titles) {
            document.Section(title, section => section.Paragraph(title + " body."), new PdfSectionOptions { StartOnNewPage = true });
        }

        PdfLogicalPage page = PdfDocument.Load(document.ToBytes()).Read().Pages[0];
        PdfLogicalListItem[] entries = page.ListItems.Where(static item => item.IsContentsEntry).ToArray();

        Assert.Equal(titles.OrderBy(static title => title), entries.Select(static entry => entry.Text).OrderBy(static title => title));
        Assert.All(entries, entry => Assert.Equal((Array.IndexOf(titles, entry.Text) + 2).ToString(System.Globalization.CultureInfo.InvariantCulture), entry.TargetPageLabel));
    }

    [Fact]
    public void ContentsEntries_KeepTheirPageNumbersInImports() {
        byte[] bytes = CreateContents(Options(tagged: true), NestedSections, startOnNewPage: true);
        string expected = "Scope — 3";

        using (OfficeIMO.Word.WordDocument word = PdfDocument.Load(bytes).ToWord(new PdfWordExportOptions()))
        using (var docx = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(new System.IO.MemoryStream(word.ToBytes()), false)) {
            Assert.Contains(docx.MainDocumentPart!.Document!.Body!.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>(),
                paragraph => paragraph.ParagraphProperties?.NumberingProperties is not null && paragraph.InnerText == expected);
        }
        string html = System.Net.WebUtility.HtmlDecode(PdfDocument.Load(bytes).ToHtml(new PdfHtmlExportOptions()));
        Assert.Contains("<li>" + expected + "</li>", html, StringComparison.Ordinal);
        OfficeIMO.Rtf.RtfDocument rtf = PdfDocument.Load(bytes).Read().ToRtf(new PdfRtfExportOptions());
        Assert.Contains(rtf.Paragraphs, paragraph => paragraph.ToPlainText() == expected);
        OfficeIMO.Reader.OfficeDocumentReadResult reader = OfficeIMO.Reader.Pdf.PdfReaderAdapter.ReadDocument(
            PdfDocument.Load(bytes).Read(), sourceName: "contents.pdf");
        Assert.Contains(reader.Blocks, block => block.Kind == "list-item" && block.Text == expected);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ContentsSpanningTwoPages_ReadAsListsOnBothPages(bool tagged) {
        (string, int)[] sections = Enumerable.Range(1, 70).Select(static index => ("Topic " + index, 1)).ToArray();
        byte[] bytes = CreateContents(Options(tagged), sections, startOnNewPage: false);

        PdfDocumentReadResult read = PdfDocument.Load(bytes).Read();
        PdfLogicalListItem[] first = read.Pages[0].ListItems.Where(static item => item.IsContentsEntry).ToArray();
        PdfLogicalListItem[] second = read.Pages[1].ListItems.Where(static item => item.IsContentsEntry).ToArray();

        Assert.NotEmpty(first);
        Assert.NotEmpty(second);
        Assert.Empty(read.Pages[0].Tables);
        Assert.Empty(read.Pages[1].Tables);
        Assert.Equal(sections.Select(static section => section.Item1), first.Concat(second).Select(static entry => entry.Text));
        Assert.All(first.Concat(second), static entry => Assert.NotNull(entry.TargetPageLabel));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TwoColumnTableWithNumbers_StaysATable(bool tagged) {
        PdfDocument document = PdfDocument.Create(Options(tagged)).WithInfo(title: "Regional counts");
        document.AddTable(new[] {
            new[] { "Region", "Sites" },
            new[] { "North", "2" },
            new[] { "South", "3" },
            new[] { "East", "4" },
            new[] { "West", "5" }
        });
        // Enough pages that every count is also a valid page number.
        for (int index = 2; index <= 5; index++) document.PageBreak().AddParagraph("Page " + index);
        byte[] bytes = document.ToBytes();

        PdfLogicalPage page = PdfDocument.Load(bytes).Read().Pages[0];

        Assert.DoesNotContain(page.ListItems, static item => item.IsContentsEntry);
        PdfLogicalTable table = Assert.Single(page.Tables);
        Assert.Equal(new[] { "West", "5" }, table.Rows[table.Rows.Count - 1]);
    }

    [Theory]
    [InlineData(true, "2.50", "3.10", "3.40", "4.25")]
    [InlineData(false, "2.50", "3.10", "3.40", "4.25")]
    [InlineData(false, "2", "3", "3", "4")]
    public void DotLeaderPriceList_IsNotContents(bool tagged, string espresso, string latte, string mocha, string cocoa) {
        PdfDocument document = PdfDocument.Create(Options(tagged)).WithInfo(title: "Menu").H1("Menu");
        foreach ((string item, string price) in new[] { ("Espresso", espresso), ("Latte", latte), ("Mocha", mocha), ("Cocoa", cocoa) }) {
            var style = new PdfParagraphStyle();
            style.AddTabStop(global::OfficeIMO.OfficeLength.Points(1D), PdfTabAlignment.Right, PdfTabLeaderStyle.Dots).IsFrameRightRelative = true;
            document.AddParagraph(paragraph => paragraph.AddRuns(new[] {
                PdfTextRun.Create(item), PdfTextRun.Tab(PdfTabLeaderStyle.Dots, PdfTabAlignment.Right), PdfTextRun.Create(price)
            }), style: style);
        }
        for (int index = 2; index <= 5; index++) document.PageBreak().AddParagraph("Page " + index);

        PdfLogicalPage first = PdfDocument.Load(document.ToBytes()).Read().Pages[0];

        Assert.DoesNotContain(first.ListItems, static item => item.IsContentsEntry);
        Assert.Contains(first.Tables, table => table.Rows.Any(row => row.Contains(espresso) || row.Any(cell => cell.Contains("Espresso"))));
    }

    private static PdfCreateOptions Options(bool tagged) => Options(tagged ? PdfComplianceProfile.PdfUa1 : PdfComplianceProfile.None);

    // The bundled font satisfies the PDF/UA Unicode-mapping gate; untagged output uses it too, so only tagging differs.
    private static PdfCreateOptions Options(PdfComplianceProfile profile) {
        string? font = PdfComplianceTestFonts.FindBundledTrueTypeFont();
        Assert.NotNull(font);
        PdfCreateOptions options = new PdfCreateOptions().FontFamily("Carlito", font!);
        return profile == PdfComplianceProfile.None ? options : options.PdfUa(profile, "en-US");
    }

    private static byte[] BuildSharedRunContentsPdf() {
        string content = "BT /F1 11 Tf 150 Tw 72 700 Td (Overview............2 Methods............5) Tj ET\n" +
            "BT /F1 11 Tf 150 Tw 72 684 Td (Scope.................3 Results............6) Tj ET";
        var objects = new List<string> {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [4 0 R 7 0 R 8 0 R 9 0 R 10 0 R 11 0 R] /Count 6 >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> /Contents 5 0 R /Annots [12 0 R 13 0 R 14 0 R 15 0 R] >>",
            "<< /Length " + content.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) + " >>\nstream\n" + content + "\nendstream",
            "<< /Length 0 >>\nstream\n\nendstream"
        };
        for (int index = 0; index < 5; index++) objects.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 6 0 R >>");
        objects.Add("<< /Type /Annot /Subtype /Link /Rect [72 697 120 710] /Border [0 0 0] /Dest [7 0 R /XYZ 0 792 0] >>");
        objects.Add("<< /Type /Annot /Subtype /Link /Rect [72 681 110 694] /Border [0 0 0] /Dest [8 0 R /XYZ 0 792 0] >>");
        objects.Add("<< /Type /Annot /Subtype /Link /Rect [314 697 360 710] /Border [0 0 0] /Dest [10 0 R /XYZ 0 792 0] >>");
        objects.Add("<< /Type /Annot /Subtype /Link /Rect [320 681 366 694] /Border [0 0 0] /Dest [11 0 R /XYZ 0 792 0] >>");

        var builder = new System.Text.StringBuilder("%PDF-1.7\n");
        var offsets = new List<int>();
        for (int index = 0; index < objects.Count; index++) {
            offsets.Add(System.Text.Encoding.ASCII.GetByteCount(builder.ToString()));
            builder.Append(index + 1).Append(" 0 obj\n").Append(objects[index]).Append("\nendobj\n");
        }
        int xref = System.Text.Encoding.ASCII.GetByteCount(builder.ToString());
        builder.Append("xref\n0 ").Append(objects.Count + 1).Append("\n0000000000 65535 f \n");
        foreach (int offset in offsets) builder.Append(offset.ToString("D10", System.Globalization.CultureInfo.InvariantCulture)).Append(" 00000 n \n");
        builder.Append("trailer\n<< /Root 1 0 R /Size ").Append(objects.Count + 1).Append(" >>\nstartxref\n").Append(xref).Append("\n%%EOF\n");
        return System.Text.Encoding.ASCII.GetBytes(builder.ToString());
    }

    private static byte[] CreateContents(PdfCreateOptions options, IReadOnlyList<(string Title, int Level)> sections, bool startOnNewPage,
        PdfTabLeaderStyle leader = PdfTabLeaderStyle.Dots) {
        PdfDocument document = PdfDocument.Create(options)
            .WithInfo(title: "Contents readback")
            .TableOfContents(new PdfTableOfContentsOptions { MaxLevel = 3, Leader = leader });
        foreach ((string title, int level) in sections) {
            document.Section(title, section => section.Paragraph(title + " body."),
                new PdfSectionOptions { Level = level, StartOnNewPage = startOnNewPage });
        }
        return document.ToBytes();
    }
}
