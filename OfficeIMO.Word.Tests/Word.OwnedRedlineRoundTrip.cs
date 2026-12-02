using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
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
            XElement table = root.Element(W + "body")!.Elements(W + "tbl").Single();
            table.Descendants(W + "tcPr").First().Add(new XComment("cell annotation"), new XProcessingInstruction("vendor", "keep"));
            table.Add(new XComment("producer annotation"),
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
            XElement properties = table.Descendants(W + "tcPr").First();
            Assert.Single(properties.Nodes().OfType<XComment>(), comment => comment.Value == "cell annotation");
            Assert.Equal("keep", Assert.Single(properties.Nodes().OfType<XProcessingInstruction>(), node => node.Target == "vendor").Data);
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

    [Fact]
    public void InPlaceImageRedlineDoesNotTreatVendorDrawingMetadataAsReservedIds() {
        const string part = "word/document.xml";
        XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        using MemoryStream sourceFixture = CopyFixture("DocumentWithImages.docx");
        using MemoryStream targetFixture = CopyFixture("DocumentWithFootNotes.docx");
        EditPart(targetFixture, part, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            root.Element(W + "body")!.Elements(W + "p").First().Add(new XElement(Custom + "metadata",
                new XElement(drawing + "docPr", new XAttribute("id", uint.MaxValue), new XAttribute("name", "Vendor metadata"))));
        });
        using WordDocument source = WordDocument.Load(sourceFixture);
        using WordDocument target = WordDocument.Load(targetFixture);
        string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        try {
            WordComparisonResult findings = WordDocumentComparer.CreateRedlineDocument(source, target, output,
                new WordComparisonRedlineOptions { Mode = WordComparisonRedlineMode.InPlaceTarget });
            Assert.Contains(findings.Findings, finding => finding.Scope == WordComparisonScope.Image && finding.ChangeKind == WordComparisonChangeKind.Deleted);
            Assert.Empty(target.OpenXmlSdkFallbacks);
            using var package = ZipFile.OpenRead(output);
            using Stream xml = package.GetEntry(part)!.Open();
            XDocument main = XDocument.Load(xml);
            Assert.Contains(main.Descendants(drawing + "docPr"), node => (uint?)node.Attribute("id") == uint.MaxValue);
            Assert.Contains(main.Descendants(W + "del").Descendants(drawing + "docPr"), node => (uint?)node.Attribute("id") < uint.MaxValue);
        } finally {
            File.Delete(output);
        }
    }

    [Fact]
    public void InPlaceRedlineKeepsTheStoredGeneratedTocEntryAndItsRevision() {
        using MemoryStream targetFixture = CopyFixture("DocumentWithFootNotes.docx");
        using WordDocument target = WordDocument.Load(targetFixture);
        WordTableOfContent toc = target.AddTableOfContent();
        target.AddParagraph("Chapter for redline").Style = WordParagraphStyles.Heading1;
        using WordDocument source = WordDocument.Load(new MemoryStream(target.ToBytes()));
        var style = toc.SdtNode.ModelDescendants("pStyle").Single(node => node.WVal() == "TOC1");
        style.SetAttribute(WordXml.W, "val", "TOC2");
        target._ownedModel!.MarkChanged();

        string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".docx");
        try {
            WordDocumentComparer.CreateRedlineDocument(source, target, output,
                new WordComparisonRedlineOptions { Mode = WordComparisonRedlineMode.InPlaceTarget });
            using var package = ZipFile.OpenRead(output);
            using Stream xml = package.GetEntry("word/document.xml")!.Open();
            XDocument main = XDocument.Load(xml);
            XElement tocContent = main.Descendants(W + "sdtContent").First();
            XElement entry = Assert.Single(tocContent.Descendants(W + "p"), paragraph => paragraph.Value.Contains("Chapter for redline", StringComparison.Ordinal));
            Assert.Equal("TOC2", (string?)entry.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val"));
            Assert.Equal("TOC1", (string?)entry.Element(W + "pPr")?.Element(W + "pPrChange")?.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val"));
        } finally {
            File.Delete(output);
        }
    }
}
