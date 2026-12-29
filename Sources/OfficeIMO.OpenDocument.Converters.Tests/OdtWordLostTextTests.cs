using System.Xml.Linq;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class OdtWordLostTextTests {
    [Fact]
    public void IndexesNumberedParagraphsAndPageAnchoredShapesKeepTheirWordsInOrder() {
        using WordDocument word = Read(
            "<text:table-of-content><text:table-of-content-source><text:index-title-template>template</text:index-title-template></text:table-of-content-source>" +
            "<text:index-body><text:index-title><text:p>Contents</text:p></text:index-title><text:p>Chapter 1</text:p></text:index-body></text:table-of-content>" +
            "<draw:frame text:anchor-type=\"page\"><draw:text-box><text:p>Boxed</text:p></draw:text-box></draw:frame>" +
            "<text:numbered-paragraph text:list-id=\"n\"><text:p>First</text:p></text:numbered-paragraph>" +
            "<text:p>Between</text:p>" +
            "<text:numbered-paragraph text:list-id=\"n\"><text:p>Second</text:p></text:numbered-paragraph>").ToWord();

        Assert.Equal(new[] { "Contents", "Chapter 1", "Boxed", "First", "Between", "Second" }, Texts(word.Paragraphs));
        Assert.Equal(new[] { "First", "Second" }, Texts(word.Paragraphs.Where(paragraph => paragraph.IsListItem)));
    }

    [Fact]
    public void HeadersKeepTablesListsAndSections() {
        OdtDocument source = Read("<text:p>Body</text:p>");
        Add(source.PageLayout.Header.Element, "<text:p>Top</text:p>" +
            "<table:table><table:table-row><table:table-cell><text:p>Cell</text:p></table:table-cell></table:table-row></table:table>" +
            "<text:list><text:list-item><text:p>Item</text:p></text:list-item></text:list><text:section text:name=\"s\"><text:p>Last</text:p></text:section>");

        using WordDocument word = source.ToWord();
        WordHeaderFooter header = word.Sections[0].PageSetup.Header;

        Assert.Equal(new[] { "Top", "Item", "Last" }, Texts(header.Paragraphs));
        Assert.Equal("Cell", Assert.Single(header.Tables).Rows[0].Cells[0].Paragraphs[0].Text);
        Assert.Empty(word.ValidateDocument());
    }

    [Fact]
    public void NumberedParagraphsInAHeaderUseTheListStyleOfTheHeader() {
        OdtDocument source = Read("<text:p>Body</text:p>");
        foreach ((string part, string format) in new[] { ("content.xml", "1"), ("styles.xml", "I") }) {
            XElement root = source.Package.GetXml(part).Root!;
            XElement? styles = root.Element(OdfNamespaces.Office + "automatic-styles");
            if (styles == null) root.AddFirst(styles = new XElement(OdfNamespaces.Office + "automatic-styles"));
            styles.Add(new XElement(OdfNamespaces.Text + "list-style", new XAttribute(OdfNamespaces.Style + "name", "L1"),
                new XElement(OdfNamespaces.Text + "list-level-style-number", new XAttribute(OdfNamespaces.Text + "level", "1"),
                    new XAttribute(OdfNamespaces.Style + "num-format", format))));
        }
        Add(source.PageLayout.Header.Element, "<text:numbered-paragraph text:list-id=\"n\" text:style-name=\"L1\"><text:p>Item</text:p></text:numbered-paragraph>" +
            "<text:p>Between</text:p><text:numbered-paragraph text:list-id=\"n\"><text:p>Next</text:p></text:numbered-paragraph>");

        using WordDocument word = source.ToWord();

        var markers = WordDocumentTraversal.BuildListMarkers(word);
        Assert.Equal(new[] { "I", "II" }, word.Sections[0].PageSetup.Header.Paragraphs.Where(paragraph => paragraph.IsListItem)
            .Select(paragraph => markers[paragraph].Marker.TrimEnd('.')));
    }

    [Fact]
    public void FootnotesKeepListsAndTables() {
        using WordDocument word = Read("<text:p>Body<text:note text:note-class=\"footnote\"><text:note-citation>1</text:note-citation><text:note-body>" +
            "<text:p>Intro</text:p><text:list><text:list-item text:start-value=\"5\"><text:p>Item</text:p></text:list-item></text:list>" +
            "<text:section text:name=\"s\" text:display=\"none\"><text:p>secret</text:p></text:section>" +
            "<table:table><table:table-row><table:table-cell table:number-columns-repeated=\"2\"><text:p>Left</text:p></table:table-cell><table:covered-table-cell/><table:table-cell><text:p>Right</text:p></table:table-cell></table:table-row></table:table>" +
            "</text:note-body></text:note></text:p>").ToWord();

        string note = string.Concat(Assert.Single(word.Footnotes).Paragraphs!.Select(paragraph => paragraph.Text));
        foreach (string text in new[] { "Intro", "Item", "Left\tLeft\t\tRight" }) Assert.Contains(text, note);
        Assert.DoesNotContain("secret", note);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TablesInNotesAndInCopiedHeadersCountAgainstTheTableLimits(bool inNote) {
        const string table = "<table:table><table:table-row table:number-rows-repeated=\"2\"><table:table-cell><text:p>Cell</text:p></table:table-cell></table:table-row></table:table>";
        OdtDocument source = Read(inNote ? "<text:p>Body<text:note text:note-class=\"footnote\"><text:note-citation>1</text:note-citation><text:note-body>" +
            table + "</text:note-body></text:note></text:p>" : "<text:p>Body</text:p>");
        if (!inNote) {
            Add(source.PageLayout.Header.Element, table);
            _ = source.PageLayout.EnsureFirstFooter();
        }

        Assert.Throws<OfficeLimitExceededException>(() => source.ToWord(new OdtWordExportOptions { MaxTableCells = inNote ? 1 : 3 }));
        source.ToWord(new OdtWordExportOptions { MaxTableCells = inNote ? 2 : 4 }).Dispose();
        if (!inNote) source.ToWord(new OdtWordExportOptions { MaxTableCells = 1, IncludeHeadersAndFooters = false }).Dispose();
    }

    [Fact]
    public void ACommentBecomesAWordCommentInsteadOfTextInTheParagraph() {
        using WordDocument word = Read("<text:p>Before<office:annotation><dc:creator>Ada Byron</dc:creator><dc:date>2024-03-02T10:20:30</dc:date>" +
            "<text:p>First line</text:p><text:p>Second line</text:p></office:annotation> after</text:p>").ToWord();

        Assert.Equal("Before after", string.Concat(word.Paragraphs.Select(paragraph => paragraph.Text)));
        WordComment comment = Assert.Single(word.Comments);
        Assert.Equal("Ada Byron", comment.Author);
        Assert.Equal("AB", comment.Initials);
        Assert.Equal(new DateTime(2024, 3, 2, 10, 20, 30), comment.Created?.UtcDateTime);
        Assert.Matches("First line\\s+Second line", comment.Text);
    }

    [Fact]
    public void FormulasRubyTextFormValuesAndTextUnderImagesAreKept() {
        using WordDocument word = Read(
            "<office:forms><form:form><form:text form:id=\"name\" form:current-value=\"Ada\"/><form:checkbox form:id=\"agree\" form:label=\"Agree\" form:current-state=\"checked\"/></form:form></office:forms>" +
            "<text:p>Sum <draw:frame><draw:object><math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mfrac><mi>a</mi><mi>b</mi></mfrac></math></draw:object></draw:frame> total</text:p>" +
            "<text:p><text:ruby><text:ruby-base>Base</text:ruby-base><text:ruby-text>reading</text:ruby-text></text:ruby></text:p>" +
            "<text:p>Name <draw:control draw:control=\"name\"/> <draw:control draw:control=\"agree\"/></text:p>" +
            "<text:p><draw:frame><draw:image xlink:href=\"Pictures/gone.png\"><text:p>Caption</text:p></draw:image></draw:frame>After</text:p>").ToWord();

        Assert.Single(word.Equations);
        XElement body = XElement.Parse(OfficeIMO.TestSupport.OpenXml.WordPartXml.Body(word).OuterXml, LoadOptions.PreserveWhitespace);
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XElement ruby = Assert.Single(body.Descendants(w + "ruby"));
        Assert.Equal("reading", ruby.Element(w + "rt")!.Value);
        Assert.Equal("Base", ruby.Element(w + "rubyBase")!.Value);
        foreach (string text in new[] { "Name Ada \u2612 Agree", "Sum ab total" }) Assert.Contains(text, body.Value);
        Assert.Equal(new[] { "br", "Caption", "br", "After" }, body.Descendants(w + "p").Last().Descendants()
            .Where(node => node.Name == w + "t" && node.Value.Length > 0 || node.Name == w + "br").Select(node => node.Name == w + "t" ? node.Value : "br"));
        Assert.Empty(word.ValidateDocument());
    }

    [Fact]
    public void TextHiddenByAStyleOrSectionStaysOutOfShapes() {
        OdtDocument source = Read("<text:section text:name=\"s\" text:display=\"none\"><draw:custom-shape><text:p>in-section</text:p></draw:custom-shape></text:section>");
        AddTextStyle("content.xml", "text", "true");
        AddTextStyle("styles.xml", "text", "none");
        AddTextStyle("styles.xml", "paragraph", "none");
        Add(source.PageLayout.Header.Element, "<text:p>Top<draw:custom-shape><text:p>Shape<text:span text:style-name=\"T1\">secret</text:span>" +
            "<text:a xlink:href=\"#x\" text:style-name=\"T1\">secret</text:a></text:p><text:p text:style-name=\"P1\">secret</text:p></draw:custom-shape></text:p>");

        using WordDocument word = source.ToWord();

        string header = string.Concat(word.Sections[0].PageSetup.Header.Paragraphs.Select(paragraph => paragraph.Text));
        Assert.Contains("Shape", header);
        Assert.DoesNotContain("secret", header);
        Assert.True(Assert.Single(word.Paragraphs, paragraph => paragraph.Text.Contains("in-section")).Hidden);

        void AddTextStyle(string part, string family, string display) {
            XElement root = source.Package.GetXml(part).Root!;
            XElement? styles = root.Element(OdfNamespaces.Office + "automatic-styles");
            if (styles == null) root.AddFirst(styles = new XElement(OdfNamespaces.Office + "automatic-styles"));
            styles.Add(new XElement(OdfNamespaces.Style + "style", new XAttribute(OdfNamespaces.Style + "name", family == "text" ? "T1" : "P1"),
                new XAttribute(OdfNamespaces.Style + "family", family),
                new XElement(OdfNamespaces.Style + "text-properties", new XAttribute(OdfNamespaces.Text + "display", display))));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ADamagedOrOversizedFormulaIsReportedAndTheRestIsConverted(bool oversized) {
        byte[] file = Read("<text:p>Before<draw:frame><draw:object xlink:href=\"./Object 1\"/></draw:frame>after</text:p>").ToBytes();
        using var stream = new MemoryStream();
        stream.Write(file, 0, file.Length);
        using (var archive = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            using var writer = new StreamWriter(archive.CreateEntry("Object 1/content.xml", System.IO.Compression.CompressionLevel.NoCompression).Open());
            writer.Write(oversized ? "<math>" + new string(' ', 300_000) + "</math>" : "<math><broken");
        }
        stream.Position = 0;
        OdtDocument source = OdtDocument.Load(stream, new OdfLoadOptions { MaxXmlCharacters = 200_000 });

        OdfConversionResult<WordDocument> result = source.ConvertToWordWithEvidence(null);
        using WordDocument word = result.Value;

        Assert.Equal("Beforeafter", string.Concat(word.Paragraphs.Select(paragraph => paragraph.Text)));
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "source-embedded-objects");
    }

    [Fact]
    public void PdfConversionWritesRubyTextAfterItsBaseAndLeavesOutHiddenFormulas() {
        using WordDocument word = Read("<text:p><text:hidden-paragraph text:is-hidden=\"true\"/><draw:frame><draw:object><math xmlns=\"http://www.w3.org/1998/Math/MathML\"><mi>x</mi></math></draw:object></draw:frame></text:p><text:p><text:ruby><text:ruby-base>Base</text:ruby-base><text:ruby-text>reading</text:ruby-text></text:ruby></text:p>")
            .ConvertToWordWithEvidence(null, forRendering: true).Value;

        Assert.Empty(word.Equations);
        Assert.Equal("Base (reading)", string.Concat(word.Paragraphs.Select(paragraph => paragraph.Text)));
    }

    [Fact]
    public void HiddenContentStaysHiddenAndScriptsAreLeftOut() {
        OdtDocument source = Read("<text:section text:name=\"s\" text:display=\"none\"><text:p>secret-section</text:p>" +
            "<table:table><table:table-row><table:table-cell><text:p>secret-cell</text:p></table:table-cell></table:table-row></table:table></text:section>" +
            "<text:p>Shown <text:hidden-text text:is-hidden=\"true\" text:string-value=\"secret-text\"/>end<text:script>alert()</text:script></text:p>" +
            "<text:p>secret-paragraph<text:hidden-paragraph text:is-hidden=\"true\"/></text:p>");
        OdtSpan styled = source.AddParagraph("Styled ").AddRun("secret-span");
        styled.Bold = true;
        source.Package.GetXml("content.xml").Descendants(OdfNamespaces.Style + "text-properties").Single().SetAttributeValue(OdfNamespaces.Text + "display", "none");

        using WordDocument word = source.ToWord();
        List<WordParagraph> runs = word.Paragraphs.Concat(word.Tables[0].Rows[0].Cells[0].Paragraphs).ToList();

        foreach (string secret in new[] { "secret-section", "secret-cell", "secret-text", "secret-paragraph", "secret-span" })
            Assert.True(Assert.Single(runs, run => run.Text == secret).Hidden, secret);
        Assert.All(runs.Where(run => run.Text is "Shown " or "end" or "Styled "), run => Assert.NotEqual(true, run.Hidden));
        Assert.DoesNotContain(runs, run => run.Text.Contains("alert"));
    }

    [Fact]
    public void PicturesStayBetweenTheTextAroundThem() {
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
        OdtDocument source = OdtDocument.Create();
        OdtParagraph paragraph = source.AddParagraph();
        paragraph.AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "one.png" });
        paragraph.AddText("one");
        paragraph.AddImage(png, OfficeLength.Centimeters(1), OfficeLength.Centimeters(1), new OdtImageOptions { FileName = "two.png" });
        paragraph.AddText("two");

        using WordDocument word = source.ToWord();

        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(word.ToBytes()));
        using Stream part = package.GetEntry("word/document.xml")!.Open();
        Assert.Equal("#one#two", string.Concat(XDocument.Load(part).Descendants()
            .Select(static node => node.Name.LocalName switch { "t" => node.Value, "drawing" => "#", _ => "" })));
    }

    private static IEnumerable<string> Texts(IEnumerable<WordParagraph> paragraphs) =>
        paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length > 0);

    private static OdtDocument Read(string blocks) {
        OdtDocument source = OdtDocument.Create();
        Add(source.TextBody, blocks);
        return source;
    }

    private static void Add(XElement story, string blocks) {
        XElement root = XElement.Parse("<x xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" " +
            "xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" " +
            "xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:xlink=\"http://www.w3.org/1999/xlink\">" +
            blocks + "</x>", LoadOptions.PreserveWhitespace);
        story.Add(root.Elements());
    }
}
