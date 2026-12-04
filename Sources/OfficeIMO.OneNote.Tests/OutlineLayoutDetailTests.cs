namespace OfficeIMO.OneNote.Tests;

public sealed class OutlineLayoutDetailTests {
    [Fact]
    public void HiddenTextIndentsListSpacingAndLockedColumnsRoundTrip() {
        var section = new OneNoteSection { Name = "Layout" };
        var page = new OneNotePage { Title = "Details" };
        var outline = new OneNoteOutline { ListSpacing = 0.5 };
        foreach (double indent in new[] { 0.25, 1.0, 1.5 }) outline.IndentDistances.Add(indent);
        var paragraph = new OneNoteParagraph { List = new OneNoteListInfo { Ordered = true, Format = 0, Spacing = 0.75 } };
        paragraph.Runs.Add(new OneNoteTextRun { Text = "Shown " });
        paragraph.Runs.Add(new OneNoteTextRun { Text = "secret", Style = { Hidden = true } });
        outline.Children.Add(paragraph);
        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        for (int column = 0; column < 3; column++) {
            var cell = new OneNoteTableCell();
            cell.Content.Add(new OneNoteParagraph { Runs = { new OneNoteTextRun { Text = "c" + column } } });
            row.Cells.Add(cell);
        }
        row.Cells[1].IndentDistances.Add(0.625);
        table.Rows.Add(row);
        table.LockedColumns.Add(false);
        table.LockedColumns.Add(true);
        outline.Children.Add(table);
        page.Outlines.Add(outline);
        section.Pages.Add(page);

        OneNoteOutline read = Assert.Single(Assert.Single(OneNoteSection.Load(new MemoryStream(section.ToBytes())).Pages).Outlines);

        Assert.Equal(new[] { 0.25, 1.0, 1.5 }, read.IndentDistances);
        Assert.Equal(0.5, read.ListSpacing);
        var readParagraph = (OneNoteParagraph)read.Children[0];
        Assert.Equal(0.75, readParagraph.List!.Spacing);
        Assert.Equal(new bool?[] { false, true }, readParagraph.Runs.Select(run => run.Style.Hidden));
        var readTable = (OneNoteTable)read.Children[1];
        Assert.Equal(new[] { false, true, false }, readTable.LockedColumns);
        Assert.Equal(new[] { 0.625 }, readTable.Rows[0].Cells[1].IndentDistances);
    }

    [Fact]
    public void ListSpacingOutsideTheNativeRangeIsRejected() {
        var section = new OneNoteSection { Name = "Layout" };
        var page = new OneNotePage { Title = "Details" };
        page.Outlines.Add(new OneNoteOutline { ListSpacing = 25 });
        section.Pages.Add(page);

        OneNoteFormatException error = Assert.Throws<OneNoteFormatException>(() => section.ToBytes());

        Assert.Equal("ONENOTE_WRITE_LIST_SPACING", error.Code);
    }

    [Fact]
    public void AttachmentIconIsReadAndWrittenWithTheAttachment() {
        OneNoteSection fixture = OneNoteSection.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "testOneNoteEmbeddedWordDoc.one"));
        OneNoteEmbeddedFile file = fixture.Pages.SelectMany(page => OneNoteElementTraversal.Enumerate(page)).OfType<OneNoteEmbeddedFile>().First();
        Assert.NotNull(file.Icon?.Payload);
        byte[] icon = file.Icon!.Payload!.ToArray(1 << 24);

        OneNoteSection roundTrip = OneNoteSection.Load(new MemoryStream(fixture.ToBytes()));

        OneNoteEmbeddedFile written = roundTrip.Pages.SelectMany(page => OneNoteElementTraversal.Enumerate(page)).OfType<OneNoteEmbeddedFile>().First();
        Assert.Equal(icon, written.Icon?.Payload?.ToArray(1 << 24));
        Assert.Equal(file.Icon.MediaType, written.Icon!.MediaType);
    }
}
