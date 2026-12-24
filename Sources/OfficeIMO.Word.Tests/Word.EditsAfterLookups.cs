using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    /// <summary>
    /// Appending keeps what it learned about the destination, so names freed or taken between two appends must count.
    /// </summary>
    [Fact]
    public void AppendDocument_FollowsBookmarkEditsBetweenAppends() {
        using WordDocument destination = WordDocument.Create();
        destination.AddParagraph("Start");
        Append("Mark", "Other");
        Append("Mark");
        Assert.Equal(new[] { "Mark", "Other", "Mark_1" }, Names());

        // A removed name is free again, and one given by hand is taken.
        destination.Bookmarks.Single(bookmark => bookmark.Name == "Mark").Remove();
        destination.Bookmarks.Single(bookmark => bookmark.Name == "Other").Name = "Fresh";
        destination.Sections[0].PageSetup.Header.AddParagraph("Header").AddBookmark("InHeader");
        Append("Mark", "Other", "Fresh", "InHeader");
        Assert.Equal(new[] { "InHeader", "Fresh", "Mark_1", "Mark", "Other", "Fresh_1", "InHeader_1" }, Names());

        using WordDocument saved = WordDocument.Load(new MemoryStream(destination.ToBytes()));
        Assert.Equal(7, saved.Bookmarks.Select(bookmark => bookmark.Id).Distinct().Count());

        string?[] Names() => destination.Bookmarks.Select(bookmark => bookmark.Name).ToArray();

        void Append(params string[] names) {
            using WordDocument source = WordDocument.Create();
            foreach (string name in names) source.AddParagraph(name).AddBookmark(name);
            destination.AppendDocument(source);
        }
    }

    /// <summary>Removing a list drops its definition only once nothing else is numbered by it.</summary>
    [Fact]
    public void RemovingLists_KeepsNumberingThatOtherParagraphsStillUse() {
        using WordDocument document = WordDocument.Create();
        WordList first = document.AddList(WordListStyle.Numbered);
        first.AddItem("Removed");
        WordList second = document.AddList(WordListStyle.Numbered);
        second.AddItem("Moved away");
        WordList third = document.AddList(WordListStyle.Numbered);
        third.AddItem("Kept");

        first.Remove();
        // The paragraph joins the third list, so its own list has no users left and the third has two.
        third.AddItem(null, 0, second.ListItems[0]);
        second.Remove();
        third.AddItem("Last");

        using var stream = new MemoryStream(document.ToBytes());
        using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
        var main = package.MainDocumentPart!;
        int[] used = main.Document!.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.NumberingId>()
            .Select(id => id.Val!.Value).ToArray();
        int[] defined = main.NumberingDefinitionsPart!.Numbering!.Elements<DocumentFormat.OpenXml.Wordprocessing.NumberingInstance>()
            .Select(instance => instance.NumberID!.Value).ToArray();
        Assert.Equal(3, used.Length);
        Assert.Equal(defined, used.Distinct());
    }

    /// <summary>Pictures added after others were removed get parts of their own, and shared parts outlive one of their uses.</summary>
    [Fact]
    public void RemovingImages_KeepsTheContentOfTheOthers() {
        byte[][] pictures = Enumerable.Range(0, 5)
            .Select(index => OfficePngWriter.Encode(new OfficeRasterImage(4, 4, OfficeColor.FromRgb((byte)index, 0, 0)))).ToArray();
        using WordDocument document = WordDocument.Create();
        for (int index = 0; index < 3; index++) Add(index);
        document.Images[1].Remove();
        document.Images[0].Remove();
        Add(3);
        Add(4);

        using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { pictures[2], pictures[3], pictures[4] }, saved.Images.Select(image => image.ToBytes()));

        void Add(int index) => document.AddParagraph().AddImage(pictures[index], OfficeLength.Pixels(16), OfficeLength.Pixels(16));
    }

    /// <summary>A content control is found by the tag it has now.</summary>
    [Fact]
    public void GetContentControl_FollowsTagEdits() {
        using WordDocument document = WordDocument.Create();
        WordStructuredDocumentTag control = document.AddStructuredDocumentTag("Text", "Title", "Before");
        Assert.NotNull(document.GetContentControl<WordStructuredDocumentTag>("Before"));

        control.Tag = "After";
        Assert.Null(document.GetContentControl<WordStructuredDocumentTag>("Before"));
        Assert.Equal("Text", document.GetContentControl<WordStructuredDocumentTag>("After")!.Text);

        control.Remove();
        Assert.Null(document.GetContentControl<WordStructuredDocumentTag>("After"));
    }
}
