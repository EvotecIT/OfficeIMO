using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.TestSupport;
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

    /// <summary>A part name may be written with or without percent-encoding; both name the same picture.</summary>
    [Fact]
    public void RemovingAnImage_KeepsAPartThatAHeaderNamesWithoutEscapes() {
        byte[] picture = OfficePngWriter.Encode(new OfficeRasterImage(4, 4, OfficeColor.FromRgb(1, 2, 3)));
        byte[] package;
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph().AddImage(picture, OfficeLength.Pixels(16), OfficeLength.Pixels(16));
            document.Sections[0].PageSetup.Header.AddParagraph().AddImage(picture, OfficeLength.Pixels(16), OfficeLength.Pixels(16));
            package = document.ToBytes();
        }
        string headerRels = PackageEntries.Names(package).Single(name => name.Contains("_rels/header") && PackageEntries.ReadText(package, name).Contains("image"));
        string target = Target(headerRels), name = target.Substring(target.LastIndexOf('/') + 1);
        string bodyTarget = Target("word/_rels/document.xml.rels");
        package = PackageEntries.Rewrite(package, "word/_rels/document.xml.rels", text => text.Replace(bodyTarget, target.Replace(name, "%" + ((int)name[0]).ToString("X2") + name.Substring(1))));

        using WordDocument edited = WordDocument.Load(new MemoryStream(package));
        edited.Images[0].Remove();
        using WordDocument saved = WordDocument.Load(new MemoryStream(edited.ToBytes()));
        Assert.Equal(picture, Assert.Single(saved.Sections[0].PageSetup.Header.Images).ToBytes());

        string Target(string part) => PackageEntries.ReadXml(package, part).Root!.Elements()
            .Single(link => ((string)link.Attribute("Type")!).EndsWith("/image", StringComparison.Ordinal)).Attribute("Target")!.Value;
    }

    /// <summary>A count follows the results that fields before it were given.</summary>
    [Fact]
    public void UpdateFields_CountsWordsAddedByEarlierFields() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Two words ").AddField(WordFieldType.NumWords);
        document.AddParagraph().AddField(WordFieldType.Quote, parameters: new List<string> { "\"one two three four five\"" });
        document.AddParagraph("Total ").AddField(WordFieldType.NumWords);
        int[] counts = document.UpdateFields().Results.Where(result => result.FieldType == WordFieldType.NumWords)
            .Select(result => int.Parse(result.ResultText!, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        Assert.True(counts[1] > counts[0], string.Join(",", counts));
    }

    /// <summary>A count field that got longer is part of the next count.</summary>
    [Fact]
    public void UpdateFields_CountsCharactersAddedByAnEarlierCount() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph(new string('a', 100)).AddField(WordFieldType.NumChars);
        document.AddParagraph().AddField(WordFieldType.NumChars);
        foreach (WordField field in document.Fields) field.Text = "0";
        int[] counts = document.UpdateFields().Results.Select(result => int.Parse(result.ResultText!, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        Assert.Equal(counts[0] + 2, counts[1]);
    }

    /// <summary>A list follows a style that is renamed to a heading between two items.</summary>
    [Fact]
    public void AddItem_FollowsAStyleRenamedToAHeading() {
        using WordDocument document = WordDocument.Create();
        WordStyle style = document.Styles.AddParagraphStyle("Custom");
        WordList list = document.AddList(WordListStyle.Bulleted);
        list.AddItem("First").SetStyleId(style.StyleId);
        list.AddItem("Second");
        Assert.False(list.IsToc);
        document.Styles.Remove("Heading1");
        style.Name = "heading 1";
        Assert.True(list.IsToc);
        Assert.StartsWith("Heading", list.AddItem("Third").Style.ToString());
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
