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
