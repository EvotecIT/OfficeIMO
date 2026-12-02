using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Theory]
    [InlineData("word-authored-threaded-comments.docx")]
    [InlineData("imported-related-part-comments-revisions.docx")]
    public void ReviewInspectionAndThreadMetadataSurviveOwnedSave(string name) {
        using MemoryStream fixture = CopyFixture(Path.Combine("Word", "PremiumGaps", "ReviewRedline", name));
        using WordDocument document = WordDocument.Load(fixture);
        WordReviewReport original = document.InspectReviewReport();
        Assert.NotEmpty(original.Comments);
        WordParagraph held = document.AddParagraph("A pending edit");
        document.AddSection();
        held.Text = "Retained body edit";

        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        Assert.True(document.IsSdkDeferred);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(original.ToJson(), reopened.InspectReviewReport().ToJson());
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Retained body edit");
        Assert.True(reopened.IsSdkDeferred);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void FinalizingWordAuthoredMovesPreservesPendingEditsAndCompatibilityMarkup(bool accept) {
        const string part = "word/document.xml";
        const string movedText = "Word-authored move source";
        using MemoryStream fixture = CopyFixture(Path.Combine("Word", "PremiumGaps", "ReviewRedline",
            "word-authored-move-formatting-revisions.docx"));
        EditPart(fixture, part, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement revision = root.Descendants(W + (accept ? "moveTo" : "moveFrom"))
                .Single(element => element.Value == movedText);
            revision.Add(new XComment("producer annotation"), new XElement(Custom + "moveMetadata",
                new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback")))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordParagraph held = document.AddParagraph("Pending edit");
        if (accept) document.AcceptRevisions();
        else document.RejectRevisions();
        held.Text = "Edited after finalizing revisions";

        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Edited after finalizing revisions");
        Assert.Empty(reopened.InspectReview().Revisions);
        Assert.Single(reopened.Paragraphs, paragraph => paragraph.Text == movedText);

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XDocument main = XDocument.Load(xml);
        Assert.Single(main.DescendantNodes().OfType<XComment>(), comment => comment.Value == "producer annotation");
        Assert.Equal(new[] { "choice", "fallback" }, main.Descendants(Custom + "moveMetadata").Single()
            .Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));
    }

    [Fact]
    public void ReviewFinalizationEditsLiveRunsWhileLeavingVendorRevisionsOpaque() {
        const string part = "word/document.xml";
        using MemoryStream fixture = CopyFixture(Path.Combine("Word", "PremiumGaps", "ReviewRedline",
            "word-authored-threaded-comments.docx"));
        EditPart(fixture, part, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement firstTarget = root.Descendants(W + "t").First(text => text.Value == "Word COM threaded comment target");
            firstTarget.Value = "Word COM threaded ";
            firstTarget.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            firstTarget.Parent!.AddAfterSelf(new XElement(Custom + "shadowRange",
                new XElement(W + "commentRangeEnd", new XAttribute(W + "id", "0"))),
                new XElement(W + "r", new XElement(W + "t", "comment target")));
            firstTarget.Ancestors(W + "p").Single().AddAfterSelf(new XElement(W + "p",
                Revision("ins", "901", new XElement(W + "r", new XElement(W + "t", "First insertion")),
                    new XText("\n"), new XElement(W + "r", new XElement(W + "t", "Second insertion"))),
                new XElement(Custom + "privateEdit", Revision("ins", "902")),
                Revision("del", "903", new XElement(W + "r", new XElement(W + "delText", "Restored text"),
                    new XElement(Custom + "privateText", new XElement(W + "delText", "Private text"))))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        WordReviewInfo original = document.InspectReview();
        Assert.Equal("Word COM threaded comment target", Assert.Single(original.Comments, comment => comment.Id == "0").TargetText);
        Assert.DoesNotContain(original.Revisions, revision => revision.Id == "902");
        WordParagraph held = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "First insertion");
        var accepted = document.AcceptRevisions(new WordRevisionFilter { RevisionId = "901" });
        Assert.Equal("First insertionSecond insertion", Assert.Single(accepted.MatchedRevisions).AffectedText);
        document.RejectRevisions(new WordRevisionFilter { RevisionId = "903" });
        held.Text = "Edited after promotion";

        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Edited after promotion");
        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XDocument main = XDocument.Load(xml);
        Assert.Equal("902", (string?)main.Descendants(Custom + "privateEdit").Single().Element(W + "ins")!.Attribute(W + "id"));
        Assert.Equal("Private text", main.Descendants(Custom + "privateText").Single().Element(W + "delText")!.Value);
    }

    [Fact]
    public void VisibleMarkupKeepsParagraphMarkRevisionsAndRejectRestoresPropertyAnnotations() {
        const string part = "word/document.xml";
        using MemoryStream fixture = CopyFixture(Path.Combine("Word", "PremiumGaps", "ReviewRedline",
            "word-authored-move-formatting-revisions.docx"));
        EditPart(fixture, part, root => {
            XElement previous = root.Descendants(W + "rPrChange").First().Element(W + "rPr")!;
            previous.Add(new XComment("producer annotation"), new XProcessingInstruction("vendor", "keep"));
            root.Element(W + "body")!.AddFirst(new XElement(W + "p",
                new XElement(W + "pPr", new XElement(W + "rPr", Revision("del", "901"))),
                Revision("ins", "902", new XElement(W + "r", new XElement(W + "t", "Visible addition")))));
        });

        using WordDocument document = WordDocument.Load(fixture);
        document.ConvertRevisionsToMarkup();
        WordParagraph retained = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Visible addition");
        Assert.Equal(WordUnderlineStyle.Single, retained.Underline);
        document.RejectRevisions(new WordRevisionFilter { RevisionType = WordReviewRevisionType.RunFormatting });
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Contains(reopened.InspectReview().Revisions, revision => revision.Id == "901");
        Assert.DoesNotContain(reopened.InspectReview().Revisions, revision => revision.Id == "902");
        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(part)!.Open();
        XDocument main = XDocument.Load(xml);
        XComment annotation = Assert.Single(main.DescendantNodes().OfType<XComment>(), comment => comment.Value == "producer annotation");
        Assert.Equal(W + "rPr", annotation.Parent!.Name);
        Assert.Equal("keep", annotation.Parent.Nodes().OfType<XProcessingInstruction>().Single(node => node.Target == "vendor").Data);

        document.Dispose();
        Assert.Throws<ObjectDisposedException>(document.ConvertRevisionsToMarkup);
        Assert.Throws<ObjectDisposedException>(document.AcceptRevisions);
    }

    private static XElement Revision(string name, string id, params object[] children) =>
        new(W + name, new XAttribute(W + "author", "Review test"), new XAttribute(W + "id", id), children);
}
