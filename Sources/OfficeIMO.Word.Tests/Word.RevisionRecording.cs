using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Word;
using Xunit;
using Sdk = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>Edits made through the API while change tracking is on are saved as revisions that accept and reject.</summary>
public class WordRevisionRecording {
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Author = "Reviewer";

    [Fact]
    public void ContentEditsAreRecordedAsRevisionsThatAcceptAndReject() {
        string[] original = { "Alpha", "Bravo", "Charlie Delta", "Remove me", "Last" };
        byte[] source = CreateDocument(document => {
            document.AddParagraph("Alpha");
            document.AddParagraph("Bravo");
            document.AddParagraph("Charlie").AddText(" Delta");
            document.AddParagraph("Remove me");
            document.AddParagraph("Last");
        });

        byte[] tracked = Edit(source, document => {
            document.TrackChanges = true;
            document.RevisionAuthor = Author;
            WordParagraph Run(string text) => document.Paragraphs.Single(run => run.Text == text);
            WordParagraph alpha = Run("Alpha");
            alpha.AddText(" added");
            alpha.AddParagraph("Inserted");
            Run("Bravo").Text = "Bravo changed";
            Run("Remove me").Remove();
            Run(" Delta").Remove();
            WordParagraph appended = document.AddParagraph("Appended");
            appended.AddText(" more");
            appended.Bold = true;
        });

        XDocument body = ReadDocumentXml(tracked);
        XElement[] insertions = body.Descendants(W + "ins").ToArray();
        XElement[] deletions = body.Descendants(W + "del").ToArray();
        Assert.All(insertions.Concat(deletions), revision => {
            Assert.Equal(Author, (string?)revision.Attribute(W + "author"));
            Assert.True(DateTime.TryParse((string?)revision.Attribute(W + "date"), CultureInfo.InvariantCulture,
                DateTimeStyles.AdjustToUniversal, out _));
            Assert.NotNull(revision.Attribute(W + "id"));
        });
        XElement[] paragraphs = body.Descendants(W + "p").ToArray();
        // Replaced text keeps the old text as deleted text before the new, inserted text.
        XElement bravo = paragraphs.Single(p => p.Descendants(W + "delText").Any(t => t.Value == "Bravo"));
        Assert.Equal("Bravo changed", bravo.Element(W + "ins")!.Value);
        // A removed paragraph keeps its text as deleted text and marks its paragraph mark deleted.
        XElement removed = paragraphs.Single(p => p.Descendants(W + "delText").Any(t => t.Value == "Remove me"));
        Assert.NotNull(removed.Element(W + "pPr")!.Element(W + "rPr")!.Element(W + "del"));
        // An inserted paragraph has its runs and its mark inserted; the author's own text added to it joins the insertion
        // and its formatting isn't recorded as a change.
        XElement appendedParagraph = paragraphs.Single(p => p.Descendants(W + "t").Any(t => t.Value == "Appended"));
        Assert.NotNull(appendedParagraph.Element(W + "pPr")!.Element(W + "rPr")!.Element(W + "ins"));
        Assert.Equal("Appended more", Assert.Single(appendedParagraph.Elements(W + "ins")).Value);
        Assert.Empty(appendedParagraph.Descendants(W + "rPrChange"));

        using (var package = WordprocessingDocument.Open(new MemoryStream(tracked), false)) {
            Sdk.Body sdkBody = package.MainDocumentPart!.Document!.Body!;
            Assert.Contains(sdkBody.Descendants<Sdk.InsertedRun>(), run => run.InnerText == " added");
            Assert.Contains(sdkBody.Descendants<Sdk.DeletedRun>(), run => run.InnerText == " Delta");
            Assert.Contains(sdkBody.Descendants<Sdk.Deleted>(), mark => mark.Parent is Sdk.ParagraphMarkRunProperties);
            Assert.Contains(sdkBody.Descendants<Sdk.Inserted>(), mark => mark.Parent is Sdk.ParagraphMarkRunProperties);
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }

        Assert.Equal(new[] { "Alpha added", "Inserted", "Bravo changed", "Charlie", "Last", "Appended more" },
            ParagraphTexts(Edit(tracked, document => document.AcceptRevisions())));
        Assert.Equal(original, ParagraphTexts(Edit(tracked, document => document.RejectRevisions())));
    }

    [Fact]
    public void FormattingEditsKeepThePreviousPropertiesUntilAcceptedOrRejected() {
        byte[] source = CreateDocument(document => {
            document.Properties.LastModifiedBy = "Editor";
            document.AddParagraph("Formatted").SetItalic();
        });

        byte[] tracked = Edit(source, document => {
            document.TrackChanges = true;
            WordParagraph run = document.Paragraphs.Single();
            run.Bold = true;
            run.FontSize = OfficeLength.Points(14);
            run.Italic = false;
            run.ParagraphAlignment = WordParagraphAlignment.Center;
            run.LineSpacingAfter = OfficeLength.Points(12);
        });

        XElement paragraph = ReadDocumentXml(tracked).Descendants(W + "p").Single();
        XElement runProperties = paragraph.Element(W + "r")!.Element(W + "rPr")!;
        XElement runChange = Assert.Single(runProperties.Elements(W + "rPrChange"));
        Assert.Equal("Editor", (string?)runChange.Attribute(W + "author"));
        Assert.Equal(new[] { "i", "iCs" }, runChange.Element(W + "rPr")!.Elements().Select(e => e.Name.LocalName));
        XElement paragraphChange = Assert.Single(paragraph.Element(W + "pPr")!.Elements(W + "pPrChange"));
        Assert.Equal("Editor", (string?)paragraphChange.Attribute(W + "author"));
        Assert.Empty(paragraphChange.Element(W + "pPr")!.Elements());

        // A setter that leaves the value as it was records nothing.
        XElement unchanged = ReadDocumentXml(Edit(source, document => {
            document.TrackChanges = true;
            WordParagraph run = document.Paragraphs.Single();
            run.Italic = true;
            run.ParagraphAlignment = WordParagraphAlignment.Center;
            run.ParagraphAlignment = null;
        })).Descendants(W + "p").Single();
        Assert.Empty(unchanged.Descendants(W + "rPrChange"));
        Assert.Empty(unchanged.Descendants(W + "pPrChange"));
        using (var package = WordprocessingDocument.Open(new MemoryStream(tracked), false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }

        using (WordDocument accepted = Load(Edit(tracked, document => document.AcceptRevisions()))) {
            WordParagraph run = accepted.Paragraphs.Single();
            Assert.True(run.Bold);
            Assert.False(run.Italic);
            Assert.Equal(14, run.FontSize!.Value.ToPoints());
            Assert.Equal(WordParagraphAlignment.Center, run.ParagraphAlignment);
        }
        using (WordDocument rejected = Load(Edit(tracked, document => document.RejectRevisions()))) {
            WordParagraph run = rejected.Paragraphs.Single();
            Assert.False(run.Bold);
            Assert.True(run.Italic);
            Assert.Null(run.FontSize);
            Assert.Null(run.ParagraphAlignment);
            Assert.Null(run.LineSpacingAfter);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RejectingATextEditKeepsContentTheEditDidNotChangeInItsOriginalOrder(bool symbolFirst) {
        const string Symbol = "<w:sym w:font=\"Wingdings\" w:char=\"F04A\"/>";
        byte[] created = CreateDocument(document => document.AddParagraph("Smile"));
        byte[] source = RewriteDocumentXml(created, xml => symbolFirst
            ? xml.Replace("<w:t", Symbol + "<w:t")
            : xml.Replace(">Smile</w:t>", ">Smile</w:t>" + Symbol));
        string[] original = ContentOrder(ReadDocumentXml(source).Descendants(W + "p").First());
        Assert.Equal(symbolFirst ? new[] { "sym", "Smile" } : new[] { "Smile", "sym" }, original);

        byte[] tracked = Edit(source, document => {
            document.TrackChanges = true;
            document.RevisionAuthor = Author;
            document.Paragraphs[0].Text = "Grin";
        });

        XElement paragraph = ReadDocumentXml(tracked).Descendants(W + "p").First();
        Assert.Equal("Grin", Assert.Single(paragraph.Elements(W + "ins")).Value);
        Assert.Empty(paragraph.Elements(W + "ins").Descendants(W + "sym"));
        XElement rejected = ReadDocumentXml(Edit(tracked, document => document.RejectRevisions())).Descendants(W + "p").First();
        Assert.Equal(original, ContentOrder(rejected));
        XElement accepted = ReadDocumentXml(Edit(tracked, document => document.AcceptRevisions())).Descendants(W + "p").First();
        Assert.Equal(symbolFirst ? new[] { "sym", "Grin" } : new[] { "Grin", "sym" }, ContentOrder(accepted));

        static string[] ContentOrder(XElement paragraph) => paragraph.Descendants()
            .Where(element => element.Name == W + "sym" || element.Name == W + "t" && element.Value.Length > 0)
            .Select(element => element.Name == W + "sym" ? "sym" : element.Value).ToArray();
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RemovingAFieldRecordsTheDeletionOfOnlyTheField(bool advanced) {
        byte[] source = CreateDocument(document => {
            WordParagraph paragraph = document.AddParagraph("Before ");
            paragraph.AddField(WordFieldType.NumPages, advanced: advanced);
            document.Paragraphs[0].AddText(" after");
        });
        string original = Assert.Single(ParagraphTexts(source));
        Assert.StartsWith("Before ", original);
        Assert.EndsWith(" after", original);
        Assert.True(HasField(ReadDocumentXml(source)));

        byte[] tracked = Edit(source, document => {
            document.TrackChanges = true;
            document.RevisionAuthor = Author;
            document.Paragraphs.Single(item => item.Field != null).Remove();
        });

        XElement paragraph = Assert.Single(ReadDocumentXml(tracked).Descendants(W + "p"));
        Assert.Null(paragraph.Element(W + "pPr")?.Element(W + "rPr")?.Element(W + "del"));
        Assert.DoesNotContain(paragraph.Descendants(W + "delText"), text => text.Value.Contains("Before") || text.Value.Contains("after"));
        Assert.NotEmpty(paragraph.Elements(W + "del").Descendants(W + "delInstrText"));
        using (var package = WordprocessingDocument.Open(new MemoryStream(tracked), false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }

        byte[] accepted = Edit(tracked, document => document.AcceptRevisions());
        Assert.Equal(new[] { "Before  after" }, ParagraphTexts(accepted));
        Assert.False(HasField(ReadDocumentXml(accepted)));
        byte[] rejected = Edit(tracked, document => document.RejectRevisions());
        Assert.Equal(new[] { original }, ParagraphTexts(rejected));
        Assert.True(HasField(ReadDocumentXml(rejected)));

        static bool HasField(XDocument document) =>
            document.Descendants(W + "fldSimple").Any(field => ((string?)field.Attribute(W + "instr"))?.Contains("NUMPAGES") == true) ||
            document.Descendants(W + "instrText").Any(text => text.Value.Contains("NUMPAGES"));
    }

    [Theory]
    [InlineData("shared-end")]
    [InlineData("shared-end-only")]
    [InlineData("hyperlink")]
    [InlineData("nested-simple")]
    [InlineData("field-data")]
    [InlineData("equation")]
    [InlineData("hyperlink-equation")]
    public void RemovingAFieldKeepsContentOutsideTheFieldAndRestoresItsStructure(string shape) {
        const string complexEnd = "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> NUMPAGES </w:instrText></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>3</w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/><w:t xml:space=\"preserve\"> after</w:t></w:r>";
        const string after = "<w:r><w:t xml:space=\"preserve\"> after</w:t></w:r>";
        string before = shape == "shared-end-only" ? string.Empty : "<w:r><w:t xml:space=\"preserve\">Before </w:t></w:r>";
        string field = shape switch {
            "shared-end" or "shared-end-only" => complexEnd,
            "hyperlink" => "<w:fldSimple w:instr=\" NUMPAGES \"><w:hyperlink w:anchor=\"Top\"><w:r><w:t>3</w:t></w:r></w:hyperlink></w:fldSimple>" + after,
            "nested-simple" => "<w:fldSimple w:instr=\" QUOTE \"><w:fldSimple w:instr=\" NUMPAGES \"><w:r><w:t>3</w:t></w:r></w:fldSimple></w:fldSimple>" + after,
            "field-data" => "<w:fldSimple w:instr=\" NUMPAGES \"><w:fldData xml:space=\"preserve\">AAAA</w:fldData><w:r><w:t>3</w:t></w:r></w:fldSimple>" + after,
            "hyperlink-equation" => "<w:fldSimple w:instr=\" NUMPAGES \"><w:hyperlink w:anchor=\"Top\"><m:oMath><m:r><m:t>3</m:t></m:r></m:oMath></w:hyperlink></w:fldSimple>" + after,
            _ => "<w:fldSimple w:instr=\" NUMPAGES \"><m:oMath><m:r><m:t>3</m:t></m:r></m:oMath></w:fldSimple>" + after
        };
        byte[] source = RewriteDocumentXml(CreateDocument(document => document.AddParagraph("Before ")),
            xml => xml.Replace("<w:r><w:t xml:space=\"preserve\">Before </w:t></w:r>", before + field));
        string resultText = shape is "equation" or "hyperlink-equation" ? string.Empty : "3";
        string original = (shape == "shared-end-only" ? string.Empty : "Before ") + resultText + " after";
        Assert.Equal(new[] { original }, ParagraphTexts(source));

        byte[] tracked = Edit(source, document => {
            document.TrackChanges = true;
            document.RevisionAuthor = Author;
            document.Paragraphs.First(item => item.Field != null).Remove();
        });
        using (var package = WordprocessingDocument.Open(new MemoryStream(tracked), false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }

        byte[] accepted = Edit(tracked, document => document.AcceptRevisions());
        Assert.Equal(new[] { (shape == "shared-end-only" ? string.Empty : "Before ") + " after" }, ParagraphTexts(accepted));
        XDocument acceptedXml = ReadDocumentXml(accepted);
        Assert.Empty(acceptedXml.Descendants(W + "instrText"));
        Assert.Empty(acceptedXml.Descendants(W + "fldSimple"));
        Assert.Empty(acceptedXml.Descendants().Where(element => element.Name.LocalName == "oMath"));
        byte[] rejected = Edit(tracked, document => document.RejectRevisions());
        Assert.Equal(new[] { original }, ParagraphTexts(rejected));
        XDocument rejectedXml = ReadDocumentXml(rejected);
        if (shape == "hyperlink") Assert.Equal("3", Assert.Single(rejectedXml.Descendants(W + "hyperlink")).Value);
        if (shape is "equation" or "hyperlink-equation") Assert.Single(rejectedXml.Descendants().Where(element => element.Name.LocalName == "oMath"));
    }

    [Theory]
    [InlineData("<w:r><w:t>3</w:t></w:r>", "3")]
    [InlineData("<m:oMath><m:r><m:t>3</m:t></m:r></m:oMath>", "")]
    public void RemovingAParagraphHoldingOnlyASimpleFieldRemovesTheWholeField(string result, string resultText) {
        byte[] source = RewriteDocumentXml(CreateDocument(document => {
            document.AddParagraph("Field ");
            document.AddParagraph("Next");
        }), xml => xml.Replace("<w:r><w:t xml:space=\"preserve\">Field </w:t></w:r>", "<w:fldSimple w:instr=\" NUMPAGES \">" + result + "</w:fldSimple>"));
        Assert.Equal(new[] { resultText, "Next" }, ParagraphTexts(source));

        byte[] tracked = Edit(source, document => {
            document.TrackChanges = true;
            document.RevisionAuthor = Author;
            document.Paragraphs.First(item => item.Field != null).Remove();
        });
        using (var package = WordprocessingDocument.Open(new MemoryStream(tracked), false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package));
        }

        byte[] accepted = Edit(tracked, document => document.AcceptRevisions());
        Assert.Equal(new[] { "Next" }, ParagraphTexts(accepted));
        XDocument acceptedXml = ReadDocumentXml(accepted);
        Assert.Empty(acceptedXml.Descendants(W + "fldSimple"));
        Assert.Empty(acceptedXml.Descendants(W + "instrText"));
        Assert.Empty(acceptedXml.Descendants().Where(element => element.Name.LocalName == "oMath"));
        byte[] rejected = Edit(tracked, document => document.RejectRevisions());
        Assert.Equal(new[] { resultText, "Next" }, ParagraphTexts(rejected));
        Assert.Contains(ReadDocumentXml(rejected).Descendants(W + "instrText"), text => text.Value.Contains("NUMPAGES"));
    }

    private static byte[] RewriteDocumentXml(byte[] source, Func<string, string> rewrite) {
        var output = new MemoryStream();
        output.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            string rewritten = rewrite(xml);
            Assert.NotEqual(xml, rewritten);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
            writer.Write(rewritten);
        }
        return output.ToArray();
    }

    private static byte[] CreateDocument(Action<WordDocument> build) {
        using var stream = new MemoryStream();
        using (WordDocument document = WordDocument.Create(stream)) {
            build(document);
            document.Save();
        }
        return stream.ToArray();
    }

    private static WordDocument Load(byte[] bytes) => WordDocument.Load(new MemoryStream(bytes));

    private static byte[] Edit(byte[] source, Action<WordDocument> edit) {
        var output = new MemoryStream();
        using (WordDocument document = Load(source)) {
            edit(document);
            document.Save(output);
        }
        return output.ToArray();
    }

    private static XDocument ReadDocumentXml(byte[] bytes) {
        using var archive = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream stream = archive.GetEntry("word/document.xml")!.Open();
        return XDocument.Load(stream);
    }

    // The visible text of each body paragraph, read with the Open XML SDK.
    private static string[] ParagraphTexts(byte[] bytes) {
        using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        return package.MainDocumentPart!.Document!.Body!.Elements<Sdk.Paragraph>()
            .Select(p => string.Concat(p.Descendants<Sdk.Text>().Select(t => t.Text))).ToArray();
    }
}
