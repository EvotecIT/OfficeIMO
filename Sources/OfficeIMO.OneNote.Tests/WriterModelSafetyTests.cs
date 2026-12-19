namespace OfficeIMO.OneNote.Tests;

public sealed class WriterModelSafetyTests {
    [Fact]
    public void WriterRejectsCyclicConflictPagesBeforeDescending() {
        var section = OneNoteSection.Create().Name("Cycle");
        var page = new OneNotePage { Title = "Current" };
        page.AddConflictPage(page);
        section.AddPage(page);

        OneNoteFormatException exception = Assert.Throws<OneNoteFormatException>(() =>
            section.ToBytes(NoRoundTrip()));

        Assert.Equal("ONENOTE_WRITE_PAGE_CYCLE", exception.Code);
    }

    [Fact]
    public void WriterRejectsRelatedPageDepthPastTheConfiguredLimit() {
        OneNoteSection section = CreateConflictChain(4);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            section.ToBytes(new OneNoteSaveOptions {
                MaxPageRelationshipDepth = 3,
                ValidateRoundTrip = false
            }));

        Assert.Equal("ONENOTE_WRITE_PAGE_DEPTH", exception.Code);
    }

    [Fact]
    public void WriterAllowsRelatedPageDepthAtTheConfiguredLimit() {
        byte[] data = (CreateConflictChain(3)).ToBytes(new OneNoteSaveOptions {
            MaxPageRelationshipDepth = 3
        });

        OneNotePage page = Assert.Single(OneNoteSection.Load(new MemoryStream(data)).Pages);
        Assert.Equal("Page 2", Assert.Single(Assert.Single(page.ConflictPages).ConflictPages).Title);
    }

    [Fact]
    public void PackageWriterPropagatesRelatedPageDepthLimits() {
        var notebook = new OneNoteNotebook { Name = "Bounded" };
        notebook.AddSection(CreateConflictChain(3));

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            notebook.ToBytes(new OneNoteSaveOptions {
                MaxPageRelationshipDepth = 2,
                ValidateRoundTrip = false
            }));

        Assert.Equal("ONENOTE_WRITE_PAGE_DEPTH", exception.Code);
    }

    [Fact]
    public void WriterRejectsIndirectContentCyclesBeforeDescending() {
        var section = OneNoteSection.Create().Name("Content cycle");
        var page = new OneNotePage { Title = "Current" };
        var outline = new OneNoteOutline();
        var paragraph = new OneNoteParagraph();
        outline.AddChild(paragraph);
        paragraph.AddChild(outline);
        page.AddOutline(outline);
        section.AddPage(page);

        OneNoteFormatException exception = Assert.Throws<OneNoteFormatException>(() =>
            section.ToBytes(NoRoundTrip()));

        Assert.Equal("ONENOTE_WRITE_CONTENT_CYCLE", exception.Code);
    }

    [Fact]
    public void WriterRejectsSharedContentAcrossTableCells() {
        var section = OneNoteSection.Create().Name("Shared content");
        var page = new OneNotePage { Title = "Current" };
        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        var first = new OneNoteTableCell();
        var second = new OneNoteTableCell();
        var paragraph = new OneNoteParagraph();
        paragraph.AddRun(new OneNoteTextRun { Text = "Shared" });
        first.AddContent(paragraph);
        second.AddContent(paragraph);
        row.AddCell(first);
        row.AddCell(second);
        table.AddRow(row);
        page.AddDirectContent(table);
        section.AddPage(page);

        OneNoteFormatException exception = Assert.Throws<OneNoteFormatException>(() =>
            section.ToBytes(NoRoundTrip()));

        Assert.Equal("ONENOTE_WRITE_SHARED_CONTENT", exception.Code);
    }

    [Fact]
    public void WriterRejectsSharedTableRowInstancesBeforeAssigningNativeIdentities() {
        var section = OneNoteSection.Create().Name("Shared row");
        var page = new OneNotePage { Title = "Current" };
        var table = new OneNoteTable();
        var row = new OneNoteTableRow();
        row.AddCell(new OneNoteTableCell());
        table.AddRow(row);
        table.AddRow(row);
        page.AddDirectContent(table);
        section.AddPage(page);

        OneNoteFormatException exception = Assert.Throws<OneNoteFormatException>(() =>
            section.ToBytes(NoRoundTrip()));

        Assert.Equal("ONENOTE_WRITE_SHARED_TABLE_ROW", exception.Code);
    }

    [Fact]
    public void WriterRejectsSharedTableCellInstancesBeforeAssigningNativeIdentities() {
        var section = OneNoteSection.Create().Name("Shared cell");
        var page = new OneNotePage { Title = "Current" };
        var table = new OneNoteTable();
        var firstRow = new OneNoteTableRow();
        var secondRow = new OneNoteTableRow();
        var cell = new OneNoteTableCell();
        firstRow.AddCell(cell);
        secondRow.AddCell(cell);
        table.AddRow(firstRow);
        table.AddRow(secondRow);
        page.AddDirectContent(table);
        section.AddPage(page);

        OneNoteFormatException exception = Assert.Throws<OneNoteFormatException>(() =>
            section.ToBytes(NoRoundTrip()));

        Assert.Equal("ONENOTE_WRITE_SHARED_TABLE_CELL", exception.Code);
    }

    [Fact]
    public void WriterRejectsSharedPageInstances() {
        var section = OneNoteSection.Create().Name("Shared page");
        var page = new OneNotePage { Title = "Current" };
        section.AddPage(page);
        section.AddPage(page);

        OneNoteFormatException exception = Assert.Throws<OneNoteFormatException>(() =>
            section.ToBytes(NoRoundTrip()));

        Assert.Equal("ONENOTE_WRITE_SHARED_PAGE", exception.Code);
    }

    [Fact]
    public void WriterRejectsContentDepthPastTheConfiguredLimit() {
        OneNoteSection section = CreateOutlineChain(4);

        OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
            section.ToBytes(new OneNoteSaveOptions {
                MaxContentDepth = 3,
                ValidateRoundTrip = false
            }));

        Assert.Equal("ONENOTE_WRITE_CONTENT_DEPTH", exception.Code);
    }

    [Fact]
    public void WriterAllowsContentDepthAtTheConfiguredLimit() {
        byte[] data = (CreateOutlineChain(3)).ToBytes(new OneNoteSaveOptions {
            MaxContentDepth = 3
        });

        OneNotePage page = Assert.Single(OneNoteSection.Load(new MemoryStream(data)).Pages);
        OneNoteOutline first = Assert.Single(page.Outlines);
        OneNoteOutline second = Assert.IsType<OneNoteOutline>(Assert.Single(first.Children));
        Assert.IsType<OneNoteOutline>(Assert.Single(second.Children));
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(255)]
    [InlineData(int.MaxValue)]
    public void WriterRejectsListLevelsOutsideTheNativeRange(int level) {
        OneNoteSection section = CreateListedSection(level);

        OneNoteFormatException exception = Assert.Throws<OneNoteFormatException>(() =>
            section.ToBytes(NoRoundTrip()));

        Assert.Equal("ONENOTE_WRITE_LIST_LEVEL", exception.Code);
        Assert.Single(Assert.Single(section.Pages).DirectContent);
    }

    [Fact]
    public void WriterRoundTripsTheMaximumNativeListLevel() {
        byte[] data = (CreateListedSection(OneNoteListFormat.MaxLevel)).ToBytes();

        OneNotePage page = Assert.Single(OneNoteSection.Load(new MemoryStream(data)).Pages);
        OneNoteParagraph paragraph = Assert.IsType<OneNoteParagraph>(
            Assert.Single(Assert.Single(page.Outlines).Children));
        Assert.Equal(OneNoteListFormat.MaxLevel, paragraph.List!.Level);
    }

    [Fact]
    public void WriterReusesASharedListDescriptorWithinAnObjectSpace() {
        var section = OneNoteSection.Create().Name("Lists");
        var page = new OneNotePage { Title = "Shared list" };
        var list = new OneNoteListFormat { Ordered = true, Level = 1 };
        for (int index = 1; index <= 2; index++) {
            var paragraph = new OneNoteParagraph { List = list };
            paragraph.AddRun(new OneNoteTextRun { Text = "Item " + index });
            page.AddDirectContent(paragraph);
        }
        section.AddPage(page);

        byte[] data = section.ToBytes();

        OneNoteOutline outline = Assert.Single(Assert.Single(OneNoteSection.Load(new MemoryStream(data)).Pages).Outlines);
        OneNoteParagraph[] paragraphs = outline.Children.Cast<OneNoteParagraph>().ToArray();
        Assert.Equal(2, paragraphs.Length);
        Assert.All(paragraphs, paragraph => Assert.Equal(1, paragraph.List!.Level));
        Assert.Equal(new[] { "Item 1", "Item 2" }, paragraphs.Select(paragraph => Assert.Single(paragraph.Runs).Text));
    }

    [Fact]
    public void WriterSeparatesEditedListDescriptorsThatRetainANativeIdentity() {
        var section = OneNoteSection.Create().Name("Lists");
        var page = new OneNotePage { Title = "Edited lists" };
        var retainedId = new OneNoteExtendedGuid(Guid.NewGuid(), 1, 17);
        var first = new OneNoteParagraph {
            List = new OneNoteListFormat { ObjectId = retainedId, Ordered = true, Format = 3, Level = 1, FontFamily = "Aptos" }
        };
        first.AddRun(new OneNoteTextRun { Text = "Numbered" });
        var second = new OneNoteParagraph {
            List = new OneNoteListFormat { ObjectId = retainedId, Ordered = false, Level = 2, FontFamily = "Calibri" }
        };
        second.AddRun(new OneNoteTextRun { Text = "Bullet" });
        page.AddDirectContent(first);
        page.AddDirectContent(second);
        section.AddPage(page);

        byte[] data = section.ToBytes();

        OneNoteParagraph[] paragraphs = Assert.Single(Assert.Single(OneNoteSection.Load(new MemoryStream(data)).Pages).Outlines)
            .Children.Cast<OneNoteParagraph>().ToArray();
        Assert.True(paragraphs[0].List!.Ordered);
        Assert.Equal(3U, paragraphs[0].List!.Format);
        Assert.Equal("Aptos", paragraphs[0].List!.FontFamily);
        Assert.False(paragraphs[1].List!.Ordered);
        Assert.Equal(2, paragraphs[1].List!.Level);
        Assert.Equal("Calibri", paragraphs[1].List!.FontFamily);
        Assert.NotEqual(paragraphs[0].List!.ObjectId, paragraphs[1].List!.ObjectId);
    }

    [Fact]
    public void WriterSeparatesEditedParagraphStylesThatRetainANativeIdentity() {
        var section = OneNoteSection.Create().Name("Styles");
        var page = new OneNotePage { Title = "Edited styles" };
        var retainedId = new OneNoteExtendedGuid(Guid.NewGuid(), 1, 17);
        var first = new OneNoteParagraph();
        first.Style.ObjectId = retainedId;
        first.Style.Alignment = OfficeAlignment.Left;
        first.AddRun(new OneNoteTextRun { Text = "Left" });
        var second = new OneNoteParagraph();
        second.Style.ObjectId = retainedId;
        second.Style.Alignment = OfficeAlignment.Right;
        second.AddRun(new OneNoteTextRun { Text = "Right" });
        page.AddDirectContent(first);
        page.AddDirectContent(second);
        section.AddPage(page);

        byte[] data = section.ToBytes();

        OneNoteParagraph[] paragraphs = Assert.Single(Assert.Single(OneNoteSection.Load(new MemoryStream(data)).Pages).Outlines)
            .Children.Cast<OneNoteParagraph>().ToArray();
        Assert.Equal(OfficeAlignment.Left, paragraphs[0].Style.Alignment);
        Assert.Equal(OfficeAlignment.Right, paragraphs[1].Style.Alignment);
        Assert.NotEqual(paragraphs[0].Style.ObjectId, paragraphs[1].Style.ObjectId);
    }

    [Fact]
    public void WriterRejectsTraversalOptionsAboveTheHardSafetyLimit() {
        OneNoteSection section = CreateOutlineChain(1);

        Assert.Throws<ArgumentOutOfRangeException>(() => section.ToBytes(new OneNoteSaveOptions {
                MaxContentDepth = OneNoteSaveOptions.MaxTraversalDepth + 1
            }));
    }

    private static OneNoteSection CreateConflictChain(int pageCount) {
        var section = OneNoteSection.Create().Name("Conflicts");
        var root = new OneNotePage { Title = "Page 0" };
        OneNotePage parent = root;
        for (int index = 1; index < pageCount; index++) {
            var child = new OneNotePage { Title = "Page " + index, IsConflictPage = true };
            parent.AddConflictPage(child);
            parent = child;
        }
        section.AddPage(root);
        return section;
    }

    private static OneNoteSection CreateOutlineChain(int elementCount) {
        var section = OneNoteSection.Create().Name("Content");
        var page = new OneNotePage { Title = "Page" };
        var root = new OneNoteOutline();
        OneNoteOutline parent = root;
        for (int index = 1; index < elementCount; index++) {
            var child = new OneNoteOutline();
            parent.AddChild(child);
            parent = child;
        }
        page.AddOutline(root);
        section.AddPage(page);
        return section;
    }

    private static OneNoteSection CreateListedSection(int level) {
        var section = OneNoteSection.Create().Name("Lists");
        var page = new OneNotePage { Title = "Page" };
        var paragraph = new OneNoteParagraph {
            List = new OneNoteListFormat { Level = level }
        };
        paragraph.AddRun(new OneNoteTextRun { Text = "Item" });
        page.AddDirectContent(paragraph);
        section.AddPage(page);
        return section;
    }

    private static OneNoteSaveOptions NoRoundTrip() => new OneNoteSaveOptions {
        ValidateRoundTrip = false
    };
}
