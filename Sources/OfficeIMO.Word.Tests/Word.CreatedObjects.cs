using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordCreatedObjectTests {
    [Fact]
    public void ReturnedHeadersAndFootersRemainAttachedToTheirSection() {
        using var document = WordDocument.Create();
        WordHeader firstHeader = document.PageSetup.Header;
        firstHeader.AddParagraph("First header");
        document.PageSetup.Footer.AddParagraph("First footer");
        var section = document.AddSection();
        WordHeader secondHeader = section.PageSetup.Header;
        WordFooter secondFooter = section.PageSetup.Footer;
        secondHeader.AddParagraph("Second header");
        secondFooter.AddParagraph("Second footer");
        Assert.Same(firstHeader, document.Sections[0].PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
        Assert.Same(secondFooter, section.PageSetup.GetFooter(OfficeHeaderFooterKind.Default));
        Assert.Same(secondHeader, section.PageSetup.Header);
        using var loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Contains(loaded.Sections[0].PageSetup.Header.Paragraphs, paragraph => paragraph.Text == "First header");
        Assert.Contains(loaded.Sections[1].PageSetup.Footer.Paragraphs, paragraph => paragraph.Text == "Second footer");
        Assert.Empty(loaded.ValidateDocument());
    }

    [Fact]
    public void FieldsRetainTheirOwnNativeRepresentationWhenTheParagraphAddsMoreFields() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        WordField first = paragraph.AddField(WordFieldType.Page);
        WordField second = paragraph.AddField(WordFieldType.NumPages, advanced: true);
        Assert.Equal(WordFieldType.Page, first.FieldType);
        Assert.Equal(WordFieldType.NumPages, second.FieldType);
        first.Text = "12";
        first.LockField = true;
        second.Text = "24";
        Assert.Equal("12", first.Text);
        Assert.Equal("24", second.Text);
        Assert.Same(paragraph, first.Paragraph);
        Assert.Same(paragraph, second.Paragraph);

        using var loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Contains(loaded.Fields, field => field.FieldType == WordFieldType.Page && field.LockField && field.Text == "12");
        Assert.Contains(loaded.Fields, field => field.FieldType == WordFieldType.NumPages && field.Text == "24");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CommentsAttachToEmptyParagraphsAndHyperlinkOnlyParagraphs(bool linked) {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        if (linked) paragraph.AddHyperlink("Linked text", new Uri("https://example.com/"));
        WordComment comment = paragraph.AddComment("Initial", "Reviewer", "RV");
        comment.Text = "Edited";
        WordComment tableComment = document.AddTable(1, 1).AddComment("Table", "Reviewer", "RV");
        tableComment.Text = "Edited table";
        using var loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { "Edited", "Edited table" }, loaded.Comments.Select(item => item.Text));
        Assert.Empty(loaded.ValidateDocument());
    }

    [Fact]
    public void ReturnedNotesAddressTheNewReferenceAndEditableBody() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Text");
        WordFootnote first = paragraph.AddFootnote("First");
        WordFootnote second = paragraph.AddFootnote("Second");
        WordEndnote end = paragraph.AddEndnote("End");
        Assert.NotEqual(first.ReferenceId, second.ReferenceId);
        first.Paragraphs![0].Text = "Updated first";
        second.Paragraphs![0].Text = "Updated second";
        end.Paragraphs![0].Text = "Updated end";
        Assert.Equal(first.ReferenceId, first.Paragraph.Footnote!.ReferenceId);
        Assert.Equal(second.ReferenceId, second.Paragraph.Footnote!.ReferenceId);
        using var loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Contains(loaded.Footnotes, note => note.Paragraphs!.Any(body => body.Text == "Updated first"));
        Assert.Contains(loaded.Footnotes, note => note.Paragraphs!.Any(body => body.Text == "Updated second"));
        Assert.Contains(loaded.Endnotes, note => note.Paragraphs!.Any(body => body.Text == "Updated end"));
    }

    [Fact]
    public void BookmarksLinksAndEquationsReturnAttachedEditableObjects() {
        using var document = WordDocument.Create();
        WordBookmark bookmark = document.AddBookmark("Original");
        bookmark.Name = "Destination";
        WordHyperlink link = document.AddBookmarkLink("Go", "Original");
        link.Anchor = "Destination";
        WordEquation equation = document.AddEquation("<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>");
        equation.Text = "y";
        using var loaded = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Contains(loaded.Bookmarks, item => item.Name == "Destination");
        Assert.Contains(loaded.Hyperlinks, item => item.Anchor == "Destination");
        Assert.Equal("y", loaded.Equations.Single().Text);
    }
}
