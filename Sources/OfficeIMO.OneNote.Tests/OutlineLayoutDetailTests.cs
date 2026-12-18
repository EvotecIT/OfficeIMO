namespace OfficeIMO.OneNote.Tests;

public sealed class OutlineLayoutDetailTests {
    [Fact]
    public void HiddenTextIndentsListSpacingAndLockedColumnsRoundTrip() {
        var section = OneNoteSection.Create().Name("Layout");
        var page = new OneNotePage { Title = "Details" };
        var outline = new OneNoteOutline { ListSpacingHalfInches = 0.5 };
        foreach (double indent in new[] { 0.25, 1.0, 1.5 }) outline.IndentDistancesHalfInches.Add(indent);
        var paragraph = new OneNoteParagraph { List = new OneNoteListFormat { Ordered = true, Format = 0, SpacingHalfInches = 0.75 } };
        paragraph.AddRun(new OneNoteTextRun { Text = "Shown " });
        paragraph.AddRun(new OneNoteTextRun { Text = "secret", Style = { Hidden = true } });
        outline.AddChild(paragraph);
        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        for (int column = 0; column < 3; column++) {
            var cell = new OneNoteTableCell();
            cell.AddContent(new OneNoteParagraph().Run(new OneNoteTextRun { Text = "c" + column }));
            row.AddCell(cell);
        }
        row.Cells[1].IndentDistancesHalfInches.Add(0.625);
        table.AddRow(row);
        table.LockedColumnList.Add(false);
        table.LockedColumnList.Add(true);
        outline.AddChild(table);
        page.AddOutline(outline);
        section.AddPage(page);

        OneNoteOutline read = Assert.Single(Assert.Single(OneNoteSection.Load(new MemoryStream(section.ToBytes())).Pages).Outlines);

        Assert.Equal(new[] { 0.25, 1.0, 1.5 }, read.IndentDistancesHalfInches);
        Assert.Equal(0.5, read.ListSpacingHalfInches);
        var readParagraph = (OneNoteParagraph)read.Children[0];
        Assert.Equal(0.75, readParagraph.List!.SpacingHalfInches);
        Assert.Equal(new bool?[] { false, true }, readParagraph.Runs.Select(run => run.Style.Hidden));
        var readTable = (OneNoteTable)read.Children[1];
        Assert.Equal(new[] { false, true, false }, readTable.LockedColumns);
        Assert.Equal(new[] { 0.625 }, readTable.Rows[0].Cells[1].IndentDistancesHalfInches);
    }

    [Fact]
    public void ClearedLockedColumnsIndentsAndListSpacingStayClearedAfterSaving() {
        var section = OneNoteSection.Create().Name("Layout");
        var page = new OneNotePage { Title = "Details" };
        var outline = new OneNoteOutline { ListSpacingHalfInches = 0.5 };
        outline.IndentDistancesHalfInches.Add(1.0);
        var paragraph = new OneNoteParagraph { List = new OneNoteListFormat { Ordered = true, Format = 0, SpacingHalfInches = 0.75 } };
        paragraph.AddRun(new OneNoteTextRun { Text = "item" });
        outline.AddChild(paragraph);
        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        var cell = new OneNoteTableCell();
        cell.AddContent(new OneNoteParagraph().Run(new OneNoteTextRun { Text = "c" }));
        cell.IndentDistancesHalfInches.Add(0.625);
        row.AddCell(cell);
        table.AddRow(row);
        table.LockedColumnList.Add(true);
        outline.AddChild(table);
        page.AddOutline(outline);
        section.AddPage(page);
        OneNoteSection loaded = OneNoteSection.Load(new MemoryStream(section.ToBytes()));
        OneNoteOutline edited = Assert.Single(Assert.Single(loaded.Pages).Outlines);
        edited.IndentDistances = Array.Empty<OfficeLength>();
        edited.ListSpacing = null;
        ((OneNoteParagraph)edited.Children[0]).List!.Spacing = null;
        var editedTable = (OneNoteTable)edited.Children[1];
        editedTable.LockedColumnList.Clear();
        editedTable.RowList[0].CellList[0].IndentDistances = Array.Empty<OfficeLength>();

        OneNoteOutline read = Assert.Single(Assert.Single(OneNoteSection.Load(new MemoryStream(loaded.ToBytes())).Pages).Outlines);

        Assert.Empty(read.IndentDistances);
        Assert.Null(read.ListSpacing);
        Assert.Null(((OneNoteParagraph)read.Children[0]).List!.Spacing);
        var readTable = (OneNoteTable)read.Children[1];
        Assert.DoesNotContain(true, readTable.LockedColumns);
        Assert.Empty(readTable.Rows[0].Cells[0].IndentDistances);
    }

    [Fact]
    public void HiddenMathRunsStayHidden() {
        var section = OneNoteSection.Create().Name("Math");
        var page = new OneNotePage { Title = "Formula" };
        var paragraph = new OneNoteParagraph();
        paragraph.AddMath(OfficeIMO.Drawing.OfficeMath.Radical(OfficeIMO.Drawing.OfficeMath.Identifier("x"), OfficeIMO.Drawing.OfficeMath.Number("3")))
            .Style.Hidden = true;
        page.AddOutline(new OneNoteOutline().Child(paragraph));
        section.AddPage(page);

        OneNoteSection read = OneNoteSection.Load(new MemoryStream(section.ToBytes()));
        OneNoteTextRun math = Assert.Single(((OneNoteParagraph)Assert.Single(Assert.Single(read.Pages).Outlines).Children[0]).Runs);
        OneNoteSection again = OneNoteSection.Load(new MemoryStream(read.ToBytes()));

        Assert.NotNull(math.MathExpression);
        Assert.True(math.Style.Hidden);
        Assert.True(Assert.Single(((OneNoteParagraph)Assert.Single(Assert.Single(again.Pages).Outlines).Children[0]).Runs).Style.Hidden);
    }

    [Fact]
    public void IndentDistancesBeyondTheNativeFloatAreRejected() {
        var section = OneNoteSection.Create().Name("Layout");
        var page = new OneNotePage { Title = "Details" };
        var outline = new OneNoteOutline();
        outline.IndentDistancesHalfInches.Add(double.MaxValue);
        page.AddOutline(outline);
        section.AddPage(page);

        OneNoteFormatException error = Assert.Throws<OneNoteFormatException>(() => section.ToBytes());

        Assert.Equal("ONENOTE_WRITE_INDENT_DISTANCES", error.Code);
    }

    [Fact]
    public void ListSpacingOutsideTheNativeRangeIsRejected() {
        var section = OneNoteSection.Create().Name("Layout");
        var page = new OneNotePage { Title = "Details" };
        page.AddOutline(new OneNoteOutline { ListSpacingHalfInches = 25 });
        section.AddPage(page);

        OneNoteFormatException error = Assert.Throws<OneNoteFormatException>(() => section.ToBytes());

        Assert.Equal("ONENOTE_WRITE_LIST_SPACING", error.Code);
    }

    [Fact]
    public void AttachmentIconIsReadAndWrittenWithTheAttachment() {
        OneNoteSection fixture = OneNoteSection.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "testOneNoteEmbeddedWordDoc.one"));
        OneNoteEmbeddedFile file = fixture.Pages.SelectMany(page => OneNoteElementTraversal.Enumerate(page)).OfType<OneNoteEmbeddedFile>().First();
        Assert.NotNull(file.Icon?.Bytes);
        byte[] icon = file.Icon!.Bytes!.ToBytes(1 << 24);

        OneNoteSection roundTrip = OneNoteSection.Load(new MemoryStream(fixture.ToBytes()));

        OneNoteEmbeddedFile written = roundTrip.Pages.SelectMany(page => OneNoteElementTraversal.Enumerate(page)).OfType<OneNoteEmbeddedFile>().First();
        Assert.Equal(icon, written.Icon?.Bytes?.ToBytes(1 << 24));
        Assert.Equal(file.Icon.MediaType, written.Icon!.MediaType);
    }
}
