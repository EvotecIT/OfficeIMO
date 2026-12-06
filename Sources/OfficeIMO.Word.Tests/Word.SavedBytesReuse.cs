using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>
/// A disposed document keeps a copy of its package for paragraphs read afterwards. When nothing changed since the last
/// save, that copy is the saved bytes; any later edit, in any part, must still reach it.
/// </summary>
public partial class Word {
    [Fact]
    public void SavedBytesAreReusedWhileNoPartChanges() {
        using WordDocument document = WordDocument.Create();
        document.PageSetup.Header.AddParagraph("Header");
        document.AddParagraph("Body");

        byte[] saved = document.ToBytes();

        byte[] current = document.Model.CurrentBytes();
        Assert.Equal(saved, current);
        Assert.Same(current, document.Model.CurrentBytes());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EditAfterSaveReachesParagraphsReadAfterDisposal(bool editHeader) {
        WordParagraph body;
        WordParagraph header;
        using (WordDocument document = WordDocument.Create()) {
            header = document.PageSetup.Header.AddParagraph("Header");
            body = document.AddParagraph("Body");
            byte[] saved = document.ToBytes();

            if (editHeader) header.Text = "Header edited after save";
            else body.Text = "Body edited after save";

            Assert.NotEqual(saved, document.Model.CurrentBytes());
        }

        Assert.Equal(editHeader ? "Header edited after save" : "Header", header.Text);
        Assert.Equal(editHeader ? "Body" : "Body edited after save", body.Text);
    }
}
