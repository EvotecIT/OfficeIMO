using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    private static readonly Regex RevisionMarkup = new(
        @"<w:(\w+Change|ins|del|moveFrom|moveTo|moveFromRange(Start|End)|moveToRange(Start|End)|cellIns|cellDel|cellMerge|customXml\w*Range(Start|End))[\s/>]",
        RegexOptions.CultureInvariant);

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AcceptAndRejectAllResolveRevisionsInEveryPart(bool accept) {
        var created = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("placeholder");
            document.AddList(WordListStyle.Bulleted).AddItem("Item");
            document.Save(created);
        }
        created.Position = 0;

        EditPart(created, "word/styles.xml", root => root.Add(new XElement(W + "style",
            new XAttribute(W + "type", "paragraph"), new XAttribute(W + "styleId", "Reviewed"),
            new XElement(W + "name", new XAttribute(W + "val", "Reviewed")),
            new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", "center")),
                Change("pPrChange", "1", new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", "right"))))),
            new XElement(W + "rPr", new XElement(W + "i"),
                Change("rPrChange", "2", new XElement(W + "rPr", new XElement(W + "b")))))));
        EditPart(created, "word/numbering.xml", root => {
            XElement level = root.Descendants(W + "lvl").First();
            XElement properties = level.Element(W + "pPr") ?? new XElement(W + "pPr");
            if (properties.Parent == null) level.Add(properties);
            properties.Add(Change("pPrChange", "3", new XElement(W + "pPr", new XElement(W + "ind", new XAttribute(W + "left", "4321")))));
        });
        EditPart(created, "word/document.xml", root => {
            XElement body = root.Element(W + "body")!;
            XElement section = body.Element(W + "sectPr")!;
            body.Elements().Where(element => element != section).Remove();
            section.Add(Change("sectPrChange", "4", new XElement(W + "sectPr",
                new XElement(W + "pgSz", new XAttribute(W + "w", "16838"), new XAttribute(W + "h", "11906")))));
            body.AddFirst(
                new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "rPr", Change("del", "5"))), Run("First")),
                new XElement(W + "p", Run("Second")),
                new XElement(W + "customXmlInsRangeStart", new XAttribute(W + "id", "6"), new XAttribute(W + "author", "Review test")),
                new XElement(W + "bookmarkStart", new XAttribute(W + "id", "11"), new XAttribute(W + "name", "Control")),
                new XElement(W + "sdt", new XElement(W + "sdtPr"), new XElement(W + "sdtContent",
                    new XElement(W + "customXmlInsRangeEnd", new XAttribute(W + "id", "6")),
                    new XElement(W + "p", Run("In control")))),
                new XElement(W + "bookmarkEnd", new XAttribute(W + "id", "11")),
                new XElement(W + "tbl", new XElement(W + "tblPr"), new XElement(W + "tblGrid", new XElement(W + "gridCol")),
                    new XElement(W + "tr", new XElement(W + "tc", new XElement(W + "p", Run("Kept row")))),
                    new XElement(W + "tr", new XElement(W + "trPr", Change("ins", "7")),
                        new XElement(W + "tc", new XElement(W + "tcPr", Change("cellIns", "8")), new XElement(W + "p", Run("Inserted row"))))),
                new XElement(W + "p",
                    new XElement(W + "moveFromRangeStart", new XAttribute(W + "id", "9"), new XAttribute(W + "name", "move1"), new XAttribute(W + "author", "Review test")),
                    Change("moveFrom", "10", new XElement(W + "r", new XElement(W + "delText", "Moved"))),
                    new XElement(W + "moveFromRangeEnd", new XAttribute(W + "id", "9"))));
        });

        byte[] bytes;
        using (WordDocument document = WordDocument.Load(created)) {
            WordRevisionOperationReport report = accept ? document.AcceptRevisions(WordRevisionFilter.All()) : document.RejectRevisions(WordRevisionFilter.All());
            Assert.Contains(report.MatchedRevisions, revision => revision.LocationKind == WordReviewLocationKind.Styles);
            Assert.Contains(report.MatchedRevisions, revision => revision.LocationKind == WordReviewLocationKind.Numbering);
            bytes = document.ToBytes();
        }

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        foreach (ZipArchiveEntry entry in package.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal))) {
            using var reader = new StreamReader(entry.Open());
            Assert.DoesNotMatch(RevisionMarkup, reader.ReadToEnd());
        }

        XElement style = Part(package, "word/styles.xml").Descendants(W + "style").Single(element => (string?)element.Attribute(W + "styleId") == "Reviewed");
        Assert.Equal(accept ? "center" : "right", (string?)style.Element(W + "pPr")!.Element(W + "jc")!.Attribute(W + "val"));
        Assert.Equal(accept, style.Element(W + "rPr")!.Element(W + "i") != null);
        Assert.Equal(!accept, style.Element(W + "rPr")!.Element(W + "b") != null);
        Assert.Equal(!accept, Part(package, "word/numbering.xml").Descendants(W + "lvl").First().Descendants(W + "ind").Any(ind => (string?)ind.Attribute(W + "left") == "4321"));

        XElement documentBody = Part(package, "word/document.xml").Element(W + "body")!;
        string[] paragraphs = documentBody.Elements(W + "p").Select(paragraph => string.Concat(paragraph.Descendants(W + "t").Select(text => text.Value))).ToArray();
        // An accepted paragraph mark deletion joins the paragraph with the next one; a rejected one keeps it.
        Assert.Equal(accept ? new[] { "FirstSecond", "" } : new[] { "First", "Second", "In control", "Moved" }, paragraphs);
        // Rejected custom XML markup insertion removes the content control and keeps its content.
        Assert.Equal(accept, documentBody.Element(W + "sdt") != null);
        Assert.Contains(documentBody.Descendants(W + "t"), text => text.Value == "In control");
        Assert.Equal(accept ? 2 : 1, documentBody.Descendants(W + "tr").Count());
        Assert.Equal(!accept, (string?)documentBody.Element(W + "sectPr")!.Element(W + "pgSz")?.Attribute(W + "w") == "16838");
    }

    [Fact]
    public void AcceptingADeletedEmptyParagraphBeforeATableRemovesIt() {
        var created = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("placeholder");
            document.Save(created);
        }
        created.Position = 0;
        EditPart(created, "word/document.xml", root => {
            XElement body = root.Element(W + "body")!;
            body.Elements(W + "p").Remove();
            body.AddFirst(
                new XElement(W + "p", Run("Before")),
                new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "rPr", Change("del", "2"))),
                    new XElement(W + "bookmarkStart", new XAttribute(W + "id", "1"), new XAttribute(W + "name", "Kept"))),
                new XElement(W + "tbl", new XElement(W + "tblPr"), new XElement(W + "tblGrid", new XElement(W + "gridCol")),
                    new XElement(W + "tr", new XElement(W + "tc", new XElement(W + "p", Run("Cell"))))),
                new XElement(W + "p", Run("After")));
        });

        byte[] bytes;
        using (WordDocument document = WordDocument.Load(created)) {
            document.AcceptRevisions();
            bytes = document.ToBytes();
        }

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        XElement documentBody = Part(package, "word/document.xml").Element(W + "body")!;
        Assert.Equal(new[] { "Before", "After" }, documentBody.Elements(W + "p").Select(paragraph => string.Concat(paragraph.Descendants(W + "t").Select(text => text.Value))).ToArray());
        Assert.Single(documentBody.Descendants(W + "bookmarkStart"), bookmark => (string?)bookmark.Attribute(W + "name") == "Kept");
    }

    [Fact]
    public void RejectingACellPropertyChangeKeepsTheCellInsertion() {
        var created = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("placeholder");
            document.Save(created);
        }
        created.Position = 0;
        EditPart(created, "word/document.xml", root => {
            XElement body = root.Element(W + "body")!;
            body.Elements(W + "p").Remove();
            body.AddFirst(new XElement(W + "tbl", new XElement(W + "tblPr"), new XElement(W + "tblGrid", new XElement(W + "gridCol"), new XElement(W + "gridCol")),
                new XElement(W + "tr",
                    new XElement(W + "tc", new XElement(W + "p", Run("Kept"))),
                    new XElement(W + "tc",
                        new XElement(W + "tcPr", new XElement(W + "tcW", new XAttribute(W + "w", "2000"), new XAttribute(W + "type", "dxa")),
                            Change("cellIns", "1"),
                            Change("tcPrChange", "2", new XElement(W + "tcPr", new XElement(W + "tcW", new XAttribute(W + "w", "1000"), new XAttribute(W + "type", "dxa"))))),
                        new XElement(W + "p", Run("Inserted"))))));
        });

        using WordDocument loaded = WordDocument.Load(created);
        loaded.RejectRevisions(new WordRevisionFilter { RevisionId = "2" });
        // The insertion is still its own revision, so rejecting it afterwards removes the cell.
        loaded.RejectRevisions(new WordRevisionFilter { RevisionId = "1" });
        using var package = new ZipArchive(new MemoryStream(loaded.ToBytes()), ZipArchiveMode.Read);
        Assert.Single(Part(package, "word/document.xml").Descendants(W + "tc"));
    }

    [Fact]
    public void JoiningParagraphsKeepsRangeMarkersBetweenThemInOrder() {
        byte[] bytes = ResolveBody(accept: true,
            new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "rPr", Change("del", "1"))),
                new XElement(W + "bookmarkStart", new XAttribute(W + "id", "2"), new XAttribute(W + "name", "Span")), Run("First")),
            new XElement(W + "bookmarkEnd", new XAttribute(W + "id", "2")),
            new XElement(W + "p", Run("Second")));

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        XElement paragraph = Part(package, "word/document.xml").Element(W + "body")!.Elements(W + "p").First();
        string[] order = paragraph.Elements().Select(element => element.Name.LocalName == "r" ? (string)element : element.Name.LocalName).ToArray();
        Assert.Equal(new[] { "bookmarkStart", "First", "bookmarkEnd", "Second" }, order.Where(item => item != "pPr").ToArray());
    }

    [Theory]
    [InlineData(true, null)]
    [InlineData(false, "")]
    public void ResolvingACellMergeChangeAppliesTheRecordedVerticalMerge(bool accept, string? expectedMerge) {
        byte[] bytes = ResolveBody(accept,
            new XElement(W + "tbl", new XElement(W + "tblPr"), new XElement(W + "tblGrid", new XElement(W + "gridCol")),
                new XElement(W + "tr", new XElement(W + "tc", new XElement(W + "tcPr", new XElement(W + "vMerge", new XAttribute(W + "val", "restart"))), new XElement(W + "p", Run("Top")))),
                new XElement(W + "tr", new XElement(W + "tc",
                    new XElement(W + "tcPr", Change("cellMerge", "3", new XAttribute(W + "vMergeOrig", "cont"))),
                    new XElement(W + "p", Run("Bottom"))))));

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        XElement cell = Part(package, "word/document.xml").Descendants(W + "tc").Last();
        XElement? merge = cell.Element(W + "tcPr")?.Element(W + "vMerge");
        // Accepting keeps the split cell; rejecting restores the merge with the cell above.
        Assert.Equal(expectedMerge, merge == null ? null : (string?)merge.Attribute(W + "val") ?? string.Empty);
        Assert.Null(cell.Descendants(W + "cellMerge").FirstOrDefault());
    }

    [Fact]
    public void AcceptingOnlyAJoinKeepsThePendingFormattingChangeOfTheJoinedParagraph() {
        var created = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("placeholder");
            document.Save(created);
        }
        created.Position = 0;
        EditPart(created, "word/document.xml", root => {
            XElement body = root.Element(W + "body")!;
            body.Elements(W + "p").Remove();
            body.AddFirst(
                new XElement(W + "p",
                    new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", "center")), new XElement(W + "rPr", Change("del", "1")),
                        Change("pPrChange", "2", new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", "left"))))),
                    Run("First")),
                new XElement(W + "p", Run("Second")));
        });

        using WordDocument loaded = WordDocument.Load(created);
        loaded.AcceptRevisions(new WordRevisionFilter { RevisionId = "1" });
        // The formatting change is still pending on the joined paragraph, so rejecting it afterwards restores the alignment.
        loaded.RejectRevisions(new WordRevisionFilter { RevisionId = "2" });
        using var package = new ZipArchive(new MemoryStream(loaded.ToBytes()), ZipArchiveMode.Read);
        XElement paragraph = Assert.Single(Part(package, "word/document.xml").Element(W + "body")!.Elements(W + "p"));
        Assert.Equal("FirstSecond", string.Concat(paragraph.Descendants(W + "t").Select(text => text.Value)));
        Assert.Equal("left", (string?)paragraph.Element(W + "pPr")!.Element(W + "jc")!.Attribute(W + "val"));
        Assert.Null(paragraph.Descendants(W + "pPrChange").FirstOrDefault());
    }

    [Fact]
    public void AcceptingAJoinAfterAnEquationKeepsTheEquationParagraphProperties() {
        XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        byte[] bytes = ResolveBody(accept: true,
            new XElement(W + "p",
                new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", "center")), new XElement(W + "rPr", Change("del", "1"))),
                new XElement(m + "oMath", new XElement(m + "r", new XElement(m + "t", "x=1")))),
            new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", "right"))), Run("Next")));

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        XElement paragraph = Assert.Single(Part(package, "word/document.xml").Element(W + "body")!.Elements(W + "p"));
        Assert.Single(paragraph.Elements(m + "oMath"));
        Assert.Equal("center", (string?)paragraph.Element(W + "pPr")!.Element(W + "jc")!.Attribute(W + "val"));
    }

    [Theory]
    [InlineData(true, "center")]
    [InlineData(false, "right")]
    public void AcceptingAJoinCountsOnlyTheRenderedBranchOfAlternateContent(bool equationInFallback, string expectedAlignment) {
        // The choice needs a namespace Word doesn't understand, so the fallback is the branch Word renders.
        XNamespace m = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        XElement equation = new(m + "oMath", new XElement(m + "r", new XElement(m + "t", "x=1")));
        XElement bookmark = new(W + "bookmarkStart", new XAttribute(W + "id", "7"), new XAttribute(W + "name", "Mark"));
        XElement alternate = new(mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", mc.NamespaceName), new XAttribute(XNamespace.Xmlns + "x", "urn:example:unsupported"),
            new XElement(mc + "Choice", new XAttribute("Requires", "x"), equationInFallback ? bookmark : equation),
            new XElement(mc + "Fallback", equationInFallback ? equation : bookmark));
        byte[] bytes = ResolveBody(accept: true,
            new XElement(W + "p",
                new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", "center")), new XElement(W + "rPr", Change("del", "1"))),
                alternate),
            new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", "right"))), Run("Next")));

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        XElement paragraph = Assert.Single(Part(package, "word/document.xml").Element(W + "body")!.Elements(W + "p"));
        Assert.Equal(expectedAlignment, (string?)paragraph.Element(W + "pPr")!.Element(W + "jc")!.Attribute(W + "val"));
    }

    private static byte[] ResolveBody(bool accept, params XElement[] content) {
        var created = new MemoryStream();
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("placeholder");
            document.Save(created);
        }
        created.Position = 0;
        EditPart(created, "word/document.xml", root => {
            XElement body = root.Element(W + "body")!;
            body.Elements(W + "p").Remove();
            body.AddFirst(content);
        });

        using WordDocument loaded = WordDocument.Load(created);
        if (accept) loaded.AcceptRevisions();
        else loaded.RejectRevisions();
        return loaded.ToBytes();
    }

    private static XElement Part(ZipArchive package, string name) {
        using Stream stream = package.GetEntry(name)!.Open();
        return XDocument.Load(stream).Root!;
    }

    private static XElement Run(string text) => new(W + "r", new XElement(W + "t", text));

    private static XElement Change(string name, string id, params object[] children) =>
        new(W + name, new XAttribute(W + "id", id), new XAttribute(W + "author", "Review test"),
            new XAttribute(W + "date", "2026-01-01T00:00:00Z"), children);
}
