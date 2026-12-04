using OfficeIMO.Reader;
using OfficeIMO.Reader.Html;
using OfficeIMO.Reader.Rtf;
using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderListIdentityTests {
    [Fact]
    public void HtmlListItemsCarryTheIdentityOfTheirOwnList() {
        const string html = "<html><body><ul><li>a<ul><li>a1</li></ul></li><li>b</li></ul><ul><li>c</li></ul></body></html>";

        OfficeDocumentReadResult result = HtmlReaderAdapter.ReadContentDocument(html, "lists.html");

        OfficeDocumentBlock[] items = result.Blocks.Where(block => block.Kind == "list-item").ToArray();
        Assert.Equal(4, items.Length);
        string? outer = items[0].ListId;
        Assert.NotNull(outer);
        Assert.Equal(outer, items[2].ListId);
        Assert.NotNull(items[1].ListId);
        Assert.NotEqual(outer, items[1].ListId);
        Assert.NotNull(items[3].ListId);
        Assert.NotEqual(outer, items[3].ListId);
        Assert.NotEqual(items[1].ListId, items[3].ListId);
    }

    [Fact]
    public void RtfListItemsFromDifferentListsGetDifferentIdentities() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph("a").SetList(listId: 1);
        document.AddParagraph("b").SetList(listId: 1);
        document.AddParagraph("c").SetList(listId: 2);

        OfficeDocumentReadResult result = RtfReaderAdapter.ReadDocument(document, "lists.rtf");

        OfficeDocumentBlock[] items = result.Blocks.Where(block => block.Kind == "list-item").ToArray();
        Assert.Equal(3, items.Length);
        Assert.NotNull(items[0].ListId);
        Assert.Equal(items[0].ListId, items[1].ListId);
        Assert.NotNull(items[2].ListId);
        Assert.NotEqual(items[0].ListId, items[2].ListId);
    }
}
