using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void InPlaceRedlineCopiesWordAuthoredTableMarkupWithoutOpeningEitherInput() {
        string fixtureName = Path.Combine("Word", "PremiumGaps", "ReviewRedline", "word-authored-move-formatting-revisions.docx");
        const string part = "word/document.xml";
        using MemoryStream sourceFixture = CopyFixture(fixtureName);
        using MemoryStream targetFixture = CopyFixture(fixtureName);
        EditPart(sourceFixture, part, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            root.Element(W + "body")!.Elements(W + "tbl").Single().Add(new XComment("producer annotation"),
                new XElement(Custom + "tableMetadata", new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback")))));
        });
        EditPart(targetFixture, part, root => root.Element(W + "body")!.Elements(W + "tbl").Single().Remove());

        using WordDocument source = WordDocument.Load(sourceFixture);
        using WordDocument target = WordDocument.Load(targetFixture);
        WordParagraph held = target.AddParagraph("Pending target edit");
        string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        try {
            WordComparisonResult findings = WordDocumentComparer.CreateRedlineDocument(source, target, output,
                new WordComparisonRedlineOptions { Mode = WordComparisonRedlineMode.InPlaceTarget });
            Assert.Contains(findings.Findings, finding => finding.Scope == WordComparisonScope.Table &&
                finding.ChangeKind == WordComparisonChangeKind.Deleted);
            Assert.Empty(source.OpenXmlSdkFallbacks);
            Assert.Empty(target.OpenXmlSdkFallbacks);

            using WordDocument reopened = WordDocument.Load(output, new WordLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
            Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == "Pending target edit");
            Assert.Contains(reopened.InspectReview().Revisions, revision => revision.IsInTable &&
                revision.RevisionType == WordReviewRevisionType.Deletion &&
                revision.AffectedText.Contains("Word-authored cell formatting target", StringComparison.Ordinal));

            using var package = ZipFile.OpenRead(output);
            using Stream xml = package.GetEntry(part)!.Open();
            XElement table = XDocument.Load(xml).Descendants(Custom + "tableMetadata").Single().Parent!;
            Assert.Single(table.Nodes().OfType<XComment>(), comment => comment.Value == "producer annotation");
            Assert.Equal(new[] { "choice", "fallback" }, table.Element(Custom + "tableMetadata")!
                .Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));

            held.Text = "Edited after creating redline";
            using WordDocument savedTarget = WordDocument.Load(new MemoryStream(target.ToBytes()));
            Assert.Contains(savedTarget.Paragraphs, paragraph => paragraph.Text == "Edited after creating redline");
            Assert.Empty(savedTarget.Tables);
        } finally {
            File.Delete(output);
        }
    }
}
