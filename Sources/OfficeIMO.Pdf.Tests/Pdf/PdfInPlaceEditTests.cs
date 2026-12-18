using Xunit;

namespace OfficeIMO.Pdf.Tests;

/// <summary>Edits to a loaded document change that document, so saving it writes the edit.</summary>
public sealed class PdfInPlaceEditTests {
    [Fact]
    public void RemovingPagesThenSavingWritesTheShorterFile() {
        string path = WriteThreePages();
        try {
            using (PdfDocument pdf = PdfDocument.Load(path)) {
                pdf.Pages.Remove(OfficePageSelector.From(2));
                Assert.Equal(2, pdf.Pages.Count);
                pdf.Save();
                Assert.Equal(path, pdf.FilePath);
            }

            using PdfDocument reopened = PdfDocument.Load(path);
            Assert.Equal(new[] { "One", "Three" }, PageTexts(reopened));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void PageOrganisationEditsApplyToTheSameDocument() {
        using PdfDocument pdf = PdfDocument.Load(ThreePages());
        pdf.Pages.Move(1, OfficePageSelector.From(3));
        pdf.Pages.Duplicate(OfficePageSelector.From(1));
        pdf.Pages.Rotate(90, OfficePageSelector.From(2));
        pdf.Append(PdfDocument.Load(ThreePages()));

        Assert.Equal(new[] { "Three", "Three", "One", "Two", "One", "Two", "Three" }, PageTexts(pdf));
        Assert.Equal(90, pdf.Inspect().Pages[1].RotationDegrees);
    }

    [Fact]
    public void PropertyUpdatesStampsAndFormsApplyToTheSameDocument() {
        using PdfDocument pdf = PdfDocument.Load(ThreePages());
        pdf.UpdateProperties(new PdfDocumentProperties { Title = "Edited title" });
        pdf.Stamp.Text("STAMPED");

        Assert.Equal("Edited title", pdf.Inspect().Properties.Title);
        Assert.Contains("STAMPED", pdf.ExtractText());
    }

    [Fact]
    public void EditorResultsDescribeAnEditAlreadyApplied() {
        using PdfDocument pdf = PdfDocument.Load(ThreePages());
        PdfAttachmentEditResult added = pdf.Attachments.Add(new PdfEmbeddedFile("note.txt", new byte[] { 1, 2, 3 }));

        Assert.NotNull(added);
        Assert.Contains(pdf.Attachments.Extract(), attachment => attachment.FileName == "note.txt");
    }

    [Fact]
    public void FailedEditLeavesTheDocumentUnchanged() {
        using PdfDocument pdf = PdfDocument.Load(ThreePages());
        byte[] before = pdf.ToBytes();

        Assert.ThrowsAny<ArgumentException>(() => pdf.Pages.Remove(OfficePageSelector.From(9)));

        Assert.Equal(before, pdf.ToBytes());
    }

    [Fact]
    public void PropertyUpdatesOnACreatedDocumentApplyInPlace() {
        PdfDocument pdf = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Body"));
        pdf.UpdateProperties(new PdfDocumentProperties { Title = "Created title", Author = "Author" });

        PdfDocumentInfo info = PdfDocument.Load(pdf.ToBytes()).Inspect();
        Assert.Equal("Created title", info.Properties.Title);
        Assert.Equal("Author", info.Properties.Author);
    }

    private static string WriteThreePages() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-inplace-" + Guid.NewGuid().ToString("N") + ".pdf");
        File.WriteAllBytes(path, ThreePages());
        return path;
    }

    private static byte[] ThreePages() =>
        PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("One")).PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Two")).PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Three"))
            .ToBytes();

    private static string[] PageTexts(PdfDocument pdf) =>
        Enumerable.Range(0, pdf.Pages.Count).Select(index => pdf.Pages[index].ExtractText().Trim()).ToArray();
}
