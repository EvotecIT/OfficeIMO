using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.IWork;
using OfficeIMO.Word;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PagesHyperlinkRoundTripKeepsBoldAndFollowingTextBoxParagraph(bool inTextBox) {
        const ulong bodyId = 2;
        const ulong shapeId = 3;
        const ulong boxTextId = 4;
        const ulong hyperlinkId = 5;
        const ulong boldStyleId = 6;
        const string target = "https://example.test/pages-link";
        byte[] hyperlinkTable = Message(BytesField(1, Message(VarintField(1, 0), ReferenceField(2, hyperlinkId))));
        byte[] styleTable = Message(BytesField(1, Message(VarintField(1, 0), ReferenceField(2, boldStyleId))));
        byte[] LinkedStorage(string text) => Message(StringField(3, text), BytesField(8, styleTable), BytesField(11, hyperlinkTable));

        var records = new List<byte[]> {
            ArchiveRecord(1, 10000, Message(ReferenceField(4, bodyId)), inTextBox ? new[] { bodyId, shapeId } : new[] { bodyId }),
            ArchiveRecord(bodyId, 2001, inTextBox ? Message(StringField(3, "Body")) : LinkedStorage("Linked"),
                inTextBox ? Array.Empty<ulong>() : new[] { hyperlinkId, boldStyleId }),
            ArchiveRecord(hyperlinkId, 2032, Message(StringField(2, target))),
            ArchiveRecord(boldStyleId, 2021, Message(BytesField(11, Message(VarintField(1, 1)))))
        };
        if (inTextBox) {
            records.Add(ArchiveRecord(shapeId, 2011, Message(
                BytesField(1, Message(BytesField(1, GeometryDrawable(36f, 72f, 216f, 108f)))),
                ReferenceField(2, boxTextId)), new[] { boxTextId }));
            records.Add(ArchiveRecord(boxTextId, 2001, LinkedStorage("Linked\nFollowing paragraph"),
                new[] { hyperlinkId, boldStyleId }));
        }
        using MemoryStream package = CreatePackage(("Index/Document.iwa", FrameIwa(Message(records.ToArray()))));
        using var result = IWorkSourceDocument.Load(package, IWorkDocumentKind.Pages).ConvertToWord();
        using var reopened = WordDocument.Load(new MemoryStream(result.Value.ToBytes()));

        var main = WordPackageXml.OpenSaved(reopened).MainDocumentPart!;
        var body = main.Document!.Body!;
        var text = inTextBox ? Assert.Single(body.Descendants<TextBoxContent>()).Elements<Paragraph>()
            : body.Elements<Paragraph>();
        var paragraphs = text.Where(paragraph => paragraph.InnerText.Length > 0).ToArray();
        Assert.Equal(inTextBox ? new[] { "Linked", "Following paragraph" } : new[] { "Linked" },
            paragraphs.Select(paragraph => paragraph.InnerText));
        Hyperlink hyperlink = Assert.Single(paragraphs[0].Elements<Hyperlink>());
        Run run = Assert.Single(hyperlink.Elements<Run>());
        Assert.Equal("Linked", run.InnerText);
        Assert.NotNull(run.RunProperties?.Bold);
        Assert.True(run.RunProperties!.Bold!.Val?.Value ?? true);
        Assert.Equal(new Uri(target), main.HyperlinkRelationships.Single(relationship => relationship.Id == hyperlink.Id!.Value).Uri);
    }
}
