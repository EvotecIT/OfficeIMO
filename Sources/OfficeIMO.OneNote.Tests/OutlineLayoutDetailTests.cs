namespace OfficeIMO.OneNote.Tests;

public sealed class OutlineLayoutDetailTests {
    [Fact]
    public void HiddenTextIndentsListSpacingAndLockedColumnsRoundTrip() {
        var section = new OneNoteSection { Name = "Layout" };
        var page = new OneNotePage { Title = "Details" };
        var outline = new OneNoteOutline { ListSpacingHalfInches = 0.5 };
        foreach (double indent in new[] { 0.25, 1.0, 1.5 }) outline.IndentDistancesHalfInches.Add(indent);
        var paragraph = new OneNoteParagraph { List = new OneNoteListInfo { Ordered = true, Format = 0, SpacingHalfInches = 0.75 } };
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
        row.Cells[1].IndentDistancesHalfInches.Add(0.625);
        table.Rows.Add(row);
        table.LockedColumns.Add(false);
        table.LockedColumns.Add(true);
        outline.Children.Add(table);
        page.Outlines.Add(outline);
        section.Pages.Add(page);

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
        var section = new OneNoteSection { Name = "Layout" };
        var page = new OneNotePage { Title = "Details" };
        var outline = new OneNoteOutline { ListSpacingHalfInches = 0.5 };
        outline.IndentDistancesHalfInches.Add(1.0);
        var paragraph = new OneNoteParagraph { List = new OneNoteListInfo { Ordered = true, Format = 0, SpacingHalfInches = 0.75 } };
        paragraph.Runs.Add(new OneNoteTextRun { Text = "item" });
        outline.Children.Add(paragraph);
        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        var cell = new OneNoteTableCell();
        cell.Content.Add(new OneNoteParagraph { Runs = { new OneNoteTextRun { Text = "c" } } });
        cell.IndentDistancesHalfInches.Add(0.625);
        row.Cells.Add(cell);
        table.Rows.Add(row);
        table.LockedColumns.Add(true);
        outline.Children.Add(table);
        page.Outlines.Add(outline);
        section.Pages.Add(page);
        OneNoteSection loaded = OneNoteSection.Load(new MemoryStream(section.ToBytes()));
        OneNoteOutline edited = Assert.Single(Assert.Single(loaded.Pages).Outlines);
        edited.IndentDistances.Clear();
        edited.ListSpacing = null;
        ((OneNoteParagraph)edited.Children[0]).List!.Spacing = null;
        var editedTable = (OneNoteTable)edited.Children[1];
        editedTable.LockedColumns.Clear();
        editedTable.Rows[0].Cells[0].IndentDistances.Clear();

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
        var section = new OneNoteSection { Name = "Math" };
        var page = new OneNotePage { Title = "Formula" };
        var paragraph = new OneNoteParagraph();
        paragraph.AddMath(OfficeIMO.Drawing.OfficeMath.Radical(OfficeIMO.Drawing.OfficeMath.Identifier("x"), OfficeIMO.Drawing.OfficeMath.Number("3")))
            .Style.Hidden = true;
        page.Outlines.Add(new OneNoteOutline { Children = { paragraph } });
        section.Pages.Add(page);

        OneNoteSection read = OneNoteSection.Load(new MemoryStream(section.ToBytes()));
        OneNoteTextRun math = Assert.Single(((OneNoteParagraph)Assert.Single(Assert.Single(read.Pages).Outlines).Children[0]).Runs);
        OneNoteSection again = OneNoteSection.Load(new MemoryStream(read.ToBytes()));

        Assert.NotNull(math.MathExpression);
        Assert.True(math.Style.Hidden);
        Assert.True(Assert.Single(((OneNoteParagraph)Assert.Single(Assert.Single(again.Pages).Outlines).Children[0]).Runs).Style.Hidden);
    }

    [Fact]
    public void IndentDistancesBeyondTheNativeFloatAreRejected() {
        var section = new OneNoteSection { Name = "Layout" };
        var page = new OneNotePage { Title = "Details" };
        var outline = new OneNoteOutline();
        outline.IndentDistancesHalfInches.Add(double.MaxValue);
        page.Outlines.Add(outline);
        section.Pages.Add(page);

        OneNoteFormatException error = Assert.Throws<OneNoteFormatException>(() => section.ToBytes());

        Assert.Equal("ONENOTE_WRITE_INDENT_DISTANCES", error.Code);
    }

    [Fact]
    public void ListSpacingOutsideTheNativeRangeIsRejected() {
        var section = new OneNoteSection { Name = "Layout" };
        var page = new OneNotePage { Title = "Details" };
        page.Outlines.Add(new OneNoteOutline { ListSpacingHalfInches = 25 });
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
