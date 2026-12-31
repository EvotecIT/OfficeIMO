using Microsoft.Extensions.AI;
using Microsoft.Extensions.Documents;
using Xunit;

namespace OfficeIMO.Reader.DocumentExtraction.Tests;

public sealed class ExtractionMappingTests {
    [Fact]
    public void HeadingsOpenNestedSectionsAndEarlierContentGetsARootSection() {
        OfficeDocumentReadResult result = Result(ReaderInputKind.Word,
            Block("paragraph", "Preamble"),
            Block("heading", "Chapter", level: 1),
            Block("paragraph", "Chapter body"),
            Block("heading", "Detail", level: 2),
            Block("paragraph", "Detail body"),
            Block("heading", "Next chapter", level: 1));

        ExtractionDocument document = result.ToExtractionDocument("doc");

        Assert.Equal(3, document.Sections.Count);
        Assert.Equal("Preamble", Text(Assert.Single(document.Sections[0].Elements)));

        ExtractionDocumentSection chapter = document.Sections[1];
        var chapterHeading = Assert.IsType<ExtractionDocumentTextElement>(chapter.Elements[0]);
        Assert.Equal("heading", chapterHeading.Role);
        Assert.Equal(1, chapterHeading.HeadingLevel);
        Assert.Equal("Chapter body", Text(chapter.Elements[1]));
        var detail = Assert.IsType<ExtractionDocumentSection>(chapter.Elements[2]);
        Assert.Equal(2, Assert.IsType<ExtractionDocumentTextElement>(detail.Elements[0]).HeadingLevel);
        Assert.Equal("Detail body", Text(detail.Elements[1]));

        Assert.Equal("Next chapter", Text(Assert.Single(document.Sections[2].Elements)));
        Assert.Null(chapter.Content);
    }

    [Theory]
    [InlineData("notes.pdf!/attachments/0000/details.txt", "report.eml!/notes.pdf!/attachments/0000/details.txt")]
    [InlineData("report.eml!/notes.pdf::details.txt", "report.eml!/notes.pdf::details.txt")]
    [InlineData("notes.pdf-copy::details.txt", "report.eml!/notes.pdf")]
    [InlineData("notes.pdf", "report.eml!/notes.pdf")]
    [InlineData(null, "report.eml!/notes.pdf")]
    public void NestedContentUsesItsOwnDescendantLocatorWhenAvailable(string? itemPath, string expectedPath) {
        OfficeDocumentBlock item = Block("paragraph", "Attachment evidence");
        item.Location.Path = itemPath;
        OfficeDocumentReadResult member = Result(ReaderInputKind.Pdf, item);
        member.Source.Path = "notes.pdf";
        OfficeDocumentReadResult root = Result(ReaderInputKind.Email);
        root.Source.Path = "report.eml";
        root.NestedDocuments = new[] {
            new OfficeDocumentNestedResult { Path = "report.eml!/notes.pdf", Document = member }
        };

        ExtractionDocument document = root.ToExtractionDocument("report.eml");

        var element = Assert.Single(document.EnumerateContent().OfType<ExtractionDocumentTextElement>());
        Assert.Equal("Attachment evidence", Text(element));
        Assert.Equal(expectedPath, element.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.SourcePath]);
        Assert.Equal(itemPath, item.Location.Path);
    }

    [Fact]
    public void ListItemsKeepTheirRoleLevelMarkerAndIndex() {
        OfficeDocumentBlock item = Block("list-item", "Second step", level: 1);
        item.Marker = "2.";
        item.ListIndex = 2;

        ExtractionDocument document = Result(ReaderInputKind.Word, item).ToExtractionDocument("doc");

        var element = Assert.IsType<ExtractionDocumentTextElement>(Assert.Single(document.EnumerateContent()));
        Assert.Equal("listItem", element.Role);
        Assert.Equal("2. Second step", Text(element));
        Assert.Null(element.HeadingLevel);
        AdditionalPropertiesDictionary properties = element.Content!.AdditionalProperties!;
        Assert.Equal(1, properties[OfficeIMOExtractionPropertyNames.ListLevel]);
        Assert.Equal("2.", properties[OfficeIMOExtractionPropertyNames.ListMarker]);
        Assert.Equal(2, properties[OfficeIMOExtractionPropertyNames.ListIndex]);
    }

    [Fact]
    public void ListItemsNestInSectionsByLevel() {
        OfficeDocumentBlock Item(string text, int level, string marker) {
            OfficeDocumentBlock block = Block("list-item", text, level);
            block.Marker = marker;
            return block;
        }
        OfficeDocumentReadResult result = Result(ReaderInputKind.Word,
            Block("heading", "Steps", level: 1),
            Item("Prepare", 0, "1."),
            Item("Check power", 1, "a."),
            Item("Check cables", 1, "b."),
            Item("1. Run", 0, "1."),
            Block("paragraph", "After the list"),
            Item("Other list", 0, "-"));

        ExtractionDocument document = result.ToExtractionDocument("doc");

        ExtractionDocumentSection steps = Assert.Single(document.Sections);
        var list = Assert.IsType<ExtractionDocumentSection>(steps.Elements[1]);
        Assert.Equal("1. Prepare", Text(list.Elements[0]));
        var nested = Assert.IsType<ExtractionDocumentSection>(list.Elements[1]);
        Assert.Equal(new[] { "a. Check power", "b. Check cables" }, nested.Elements.Select(Text).ToArray());
        // A marker the reader already put in the text is not repeated.
        Assert.Equal("1. Run", Text(list.Elements[2]));
        Assert.Equal("After the list", Text(steps.Elements[2]));
        Assert.Equal("- Other list", Text(Assert.Single(Assert.IsType<ExtractionDocumentSection>(steps.Elements[3]).Elements)));
    }

    [Fact]
    public void ListIdentitySeparatesAdjacentListsAndReturnsToTheOuterList() {
        OfficeDocumentBlock Item(string text, int level, string listId) {
            OfficeDocumentBlock block = Block("list-item", text, level);
            block.Marker = "-";
            block.ListId = listId;
            return block;
        }
        OfficeDocumentReadResult result = Result(ReaderInputKind.Html,
            Item("a", 1, "outer"),
            Item("a1", 2, "first-nested"),
            Item("a2", 2, "second-nested"),
            Item("b", 1, "outer"),
            Item("c", 1, "next"));

        ExtractionDocument document = result.ToExtractionDocument("doc");

        ExtractionDocumentSection[] lists = Assert.Single(document.Sections).Elements.Cast<ExtractionDocumentSection>().ToArray();
        Assert.Equal(2, lists.Length);
        Assert.Equal("- a", Text(lists[0].Elements[0]));
        Assert.Equal("- a1", Text(Assert.Single(Assert.IsType<ExtractionDocumentSection>(lists[0].Elements[1]).Elements)));
        Assert.Equal("- a2", Text(Assert.Single(Assert.IsType<ExtractionDocumentSection>(lists[0].Elements[2]).Elements)));
        Assert.Equal("- b", Text(lists[0].Elements[3]));
        Assert.Equal(4, lists[0].Elements.Count);
        Assert.Equal("- c", Text(Assert.Single(lists[1].Elements)));
    }

    [Fact]
    public void ListMarkersAreAddedUnlessTheTextAlreadyStartsWithThem() {
        OfficeDocumentBlock numbered = Block("list-item", "1.5 liters", level: 0);
        numbered.Marker = "1.";
        OfficeDocumentBlock bullet = Block("list-item", "-5 degrees", level: 0);
        bullet.Marker = "-";
        OfficeDocumentBlock marked = Block("list-item", "2. Run", level: 0);
        marked.Marker = "2.";

        ExtractionDocument document = Result(ReaderInputKind.Html, numbered, bullet, marked).ToExtractionDocument("doc");

        Assert.Equal(new[] { "1. 1.5 liters", "- -5 degrees", "2. Run" }, document.EnumerateContent().Select(Text).ToArray());
    }

    [Fact]
    public void ListThatStartsDeeperIsRebasedOnAShallowerItem() {
        OfficeDocumentBlock Item(string text, int level) {
            OfficeDocumentBlock block = Block("list-item", text, level);
            block.Marker = "-";
            return block;
        }

        ExtractionDocument document = Result(ReaderInputKind.Word, Item("Deep", 2), Item("Shallow", 1), Item("Child", 2)).ToExtractionDocument("doc");

        var list = Assert.IsType<ExtractionDocumentSection>(Assert.Single(Assert.Single(document.Sections).Elements));
        Assert.Equal(new[] { "- Deep", "- Shallow" }, list.Elements.Take(2).Select(Text).ToArray());
        var child = Assert.IsType<ExtractionDocumentSection>(list.Elements[2]);
        Assert.Equal("- Child", Text(Assert.Single(child.Elements)));
    }

    [Fact]
    public void IdentifiedListThatStartsDeeperIsRebasedSoTheNextListNestsBelowIt() {
        // Bullets at levels 2, 0, 1 receive identities A, A, B from the reader's list sequence.
        OfficeDocumentBlock Item(string text, int level, string listId) {
            OfficeDocumentBlock block = Block("list-item", text, level);
            block.Marker = "-";
            block.ListId = listId;
            return block;
        }

        ExtractionDocument document = Result(ReaderInputKind.PowerPoint,
            Item("Deep", 2, "A"), Item("Shallow", 0, "A"), Item("Child", 1, "B")).ToExtractionDocument("doc");

        var list = Assert.IsType<ExtractionDocumentSection>(Assert.Single(Assert.Single(document.Sections).Elements));
        Assert.Equal(new[] { "- Deep", "- Shallow" }, list.Elements.Take(2).Select(Text).ToArray());
        var child = Assert.IsType<ExtractionDocumentSection>(Assert.Single(list.Elements.Skip(2)));
        Assert.Equal("- Child", Text(Assert.Single(child.Elements)));
    }

    [Fact]
    public void AnItemOpensAtMostOneNestedListBelowThePreviousOne() {
        OfficeDocumentBlock Item(string text, int level) {
            OfficeDocumentBlock block = Block("list-item", text, level);
            block.Marker = "-";
            return block;
        }

        ExtractionDocument document = Result(ReaderInputKind.PowerPoint, Item("Top", 0), Item("Malformed", 1_000_000_000)).ToExtractionDocument("doc");

        var list = Assert.IsType<ExtractionDocumentSection>(Assert.Single(Assert.Single(document.Sections).Elements));
        var child = Assert.IsType<ExtractionDocumentSection>(list.Elements[1]);
        Assert.Equal("- Malformed", Text(Assert.Single(child.Elements)));
    }

    [Theory]
    [InlineData(2)]
    [InlineData(5)]
    public void ItemsAtTheSameSkippedLevelStaySiblings(int skippedLevel) {
        OfficeDocumentBlock Item(string text, int level) {
            OfficeDocumentBlock block = Block("list-item", text, level);
            block.Marker = "-";
            return block;
        }

        ExtractionDocument document = Result(ReaderInputKind.PowerPoint,
            Item("Top", 0), Item("First", skippedLevel), Item("Second", skippedLevel), Item("Back", 0)).ToExtractionDocument("doc");

        var list = Assert.IsType<ExtractionDocumentSection>(Assert.Single(Assert.Single(document.Sections).Elements));
        Assert.Equal(3, list.Elements.Count);
        var child = Assert.IsType<ExtractionDocumentSection>(list.Elements[1]);
        Assert.Equal(new[] { "- First", "- Second" }, child.Elements.Select(Text).ToArray());
        Assert.Equal("- Back", Text(list.Elements[2]));
    }

    [Fact]
    public void AnEmptyParagraphSeparatesTwoLists() {
        OfficeDocumentBlock first = Block("list-item", "First", level: 0);
        first.Marker = "-";
        OfficeDocumentBlock second = Block("list-item", "Second", level: 0);
        second.Marker = "-";

        ExtractionDocument document = Result(ReaderInputKind.Word, first, Block("paragraph", ""), second).ToExtractionDocument("doc");

        ExtractionDocumentSection root = Assert.Single(document.Sections);
        Assert.Equal(2, root.Elements.Count);
        Assert.All(root.Elements, list => Assert.Single(Assert.IsType<ExtractionDocumentSection>(list).Elements));
    }

    [Theory]
    [InlineData("paragraph", null)]
    [InlineData("title", "title")]
    [InlineData("caption", "caption")]
    [InlineData("footnote", "footnote")]
    [InlineData("endnote", "footnote")]
    [InlineData("code", "code")]
    [InlineData("equation", "formula")]
    [InlineData("quote", "quote")]
    [InlineData("blockquote", "quote")]
    [InlineData("header", "pageHeader")]
    [InlineData("footer", "pageFooter")]
    [InlineData("page-number", "pageNumber")]
    [InlineData("speaker-notes", "speaker-notes")]
    public void BlockKindsMapToWellKnownOrPreservedRoles(string kind, string? expectedRole) {
        ExtractionDocument document = Result(ReaderInputKind.Word, Block(kind, "Text")).ToExtractionDocument("doc");

        var element = Assert.IsType<ExtractionDocumentTextElement>(Assert.Single(document.EnumerateContent()));
        Assert.Equal(expectedRole, element.Role);
        Assert.Equal(kind, element.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.BlockKind]);
    }

    [Fact]
    public void LinksFromTheSameSourceBlockBecomeTextSpanAnnotations() {
        OfficeDocumentBlock paragraph = Block("paragraph", "Open the guide, then the guide index.");
        paragraph.Location.SourceBlockIndex = 3;
        OfficeDocumentBlock other = Block("paragraph", "The guide elsewhere.");
        other.Location.SourceBlockIndex = 4;
        OfficeDocumentReadResult result = Result(ReaderInputKind.Word, paragraph, other);
        result.Links = new[] {
            new OfficeDocumentLink { Kind = "uri", Text = "guide", Uri = "https://example.test/guide", Location = new ReaderLocation { SourceBlockIndex = 3 } },
            new OfficeDocumentLink { Kind = "internal", Text = "guide index", DestinationName = "index", Location = new ReaderLocation { SourceBlockIndex = 3 } },
            new OfficeDocumentLink { Kind = "uri", Text = "missing", Uri = "https://example.test/missing", Location = new ReaderLocation { SourceBlockIndex = 3 } }
        };

        ExtractionDocument document = result.ToExtractionDocument("doc");

        ExtractionDocumentElement[] content = document.EnumerateContent().ToArray();
        IList<AIAnnotation> annotations = content[0].Content!.Annotations!;
        Assert.Equal(2, annotations.Count);
        var first = Assert.IsType<TextSpanAnnotatedRegion>(Assert.Single(annotations[0].AnnotatedRegions!));
        Assert.Equal((9, 14), (first.StartIndex!.Value, first.EndIndex!.Value));
        Assert.Equal("https://example.test/guide", annotations[0].AdditionalProperties!["uri"]);
        // Repeated text is matched in order, so the second link lands on its own occurrence.
        var second = Assert.IsType<TextSpanAnnotatedRegion>(Assert.Single(annotations[1].AnnotatedRegions!));
        Assert.Equal((25, 36), (second.StartIndex!.Value, second.EndIndex!.Value));
        Assert.Equal("link", annotations[1].AdditionalProperties!["kind"]);
        Assert.Equal("index", annotations[1].AdditionalProperties![OfficeIMOExtractionPropertyNames.LinkDestinationName]);
        Assert.Null(content[1].Content!.Annotations);
        Assert.Equal(3, Assert.IsType<List<Dictionary<string, object?>>>(document.Metadata[OfficeIMOExtractionPropertyNames.Links]).Count);
    }

    [Fact]
    public void LinkTextThatAppearsMoreOftenThanItsLinksIsNotAttached() {
        OfficeDocumentBlock paragraph = Block("paragraph", "Read the guide, then open the guide.");
        paragraph.Location.SourceBlockIndex = 1;
        OfficeDocumentReadResult result = Result(ReaderInputKind.Html, paragraph);
        result.Links = new[] {
            new OfficeDocumentLink { Kind = "uri", Text = "guide", Uri = "https://example.test/", Location = new ReaderLocation { SourceBlockIndex = 1 } }
        };

        ExtractionDocument document = result.ToExtractionDocument("doc");

        Assert.Null(Assert.Single(document.EnumerateContent()).Content!.Annotations);
        Assert.Single(Assert.IsType<List<Dictionary<string, object?>>>(document.Metadata[OfficeIMOExtractionPropertyNames.Links]));
    }

    [Fact]
    public void LinkTextThatPartlyOverlapsAPlacedLinkIsNotAttached() {
        // "Docs API" first occurs across the end of the placed "API Docs" link, so its own position is not certain.
        OfficeDocumentBlock paragraph = Block("paragraph", "Read API Docs API and Docs API");
        paragraph.Location.SourceBlockIndex = 1;
        OfficeDocumentReadResult result = Result(ReaderInputKind.Html, paragraph);
        result.Links = new[] {
            new OfficeDocumentLink { Kind = "uri", Text = "API Docs", Uri = "https://example.test/api", Location = new ReaderLocation { SourceBlockIndex = 1 } },
            new OfficeDocumentLink { Kind = "uri", Text = "Docs API", Uri = "https://example.test/docs", Location = new ReaderLocation { SourceBlockIndex = 1 } }
        };

        ExtractionDocument document = result.ToExtractionDocument("doc");

        AIAnnotation annotation = Assert.Single(Assert.Single(document.EnumerateContent()).Content!.Annotations!);
        Assert.Equal("https://example.test/api", annotation.AdditionalProperties!["uri"]);
    }

    [Fact]
    public void LinksGoToTheParagraphNamedInTheirAnchor() {
        OfficeDocumentBlock Paragraph(string anchor) {
            OfficeDocumentBlock block = Block("paragraph", "Docs");
            block.Location.SourceBlockIndex = 0;
            block.Location.BlockAnchor = anchor;
            return block;
        }
        OfficeDocumentReadResult result = Result(ReaderInputKind.PowerPoint, Paragraph("shape-1-paragraph-0000"), Paragraph("shape-1-paragraph-0001"));
        result.Links = new[] {
            new OfficeDocumentLink {
                Kind = "uri", Text = "Docs", Uri = "https://example.test/docs",
                Location = new ReaderLocation { SourceBlockIndex = 0, BlockAnchor = "shape-1-paragraph-0001-link-0000" }
            }
        };

        ExtractionDocumentElement[] content = result.ToExtractionDocument("doc").EnumerateContent().ToArray();

        Assert.Null(content[0].Content!.Annotations);
        Assert.Equal("https://example.test/docs", Assert.Single(content[1].Content!.Annotations!).AdditionalProperties!["uri"]);
    }

    [Fact]
    public void LinksStayInTheStoryOfTheirParagraph() {
        // OpenDocument restarts source block indexes per story and gives header paragraphs a story anchor.
        OfficeDocumentBlock body = Block("paragraph", "Docs");
        body.Location.SourceBlockIndex = 0;
        OfficeDocumentBlock header = Block("header", "Docs");
        header.Location.SourceBlockIndex = 0;
        header.Location.BlockAnchor = "styles.xml#Standard/header";
        OfficeDocumentReadResult result = Result(ReaderInputKind.OpenDocument, body, header);
        result.Links = new[] {
            new OfficeDocumentLink {
                Kind = "uri", Text = "Docs", Uri = "https://example.test/header",
                Location = new ReaderLocation { SourceBlockIndex = 0, BlockAnchor = "styles.xml#Standard/header" }
            }
        };

        ExtractionDocumentElement[] content = result.ToExtractionDocument("doc").EnumerateContent().ToArray();

        Assert.Null(content[0].Content!.Annotations);
        Assert.Equal("https://example.test/header", Assert.Single(content[1].Content!.Annotations!).AdditionalProperties!["uri"]);
    }

    [Fact]
    public void TablesKeepAHeaderRowAndAddressableCells() {
        var table = new ReaderTable {
            Title = "Totals",
            Columns = new[] { "Region", "Total" },
            Rows = new IReadOnlyList<string>[] { new[] { "North", "10" }, new[] { "South", "" } },
            TotalRowCount = 5,
            Truncated = true,
            Location = new ReaderLocation { BlockIndex = 0 }
        };
        OfficeDocumentReadResult result = Result(ReaderInputKind.Word);
        result.Tables = new[] { table };

        ExtractionDocument document = result.ToExtractionDocument("doc");

        var element = Assert.IsType<ExtractionDocumentTableElement>(Assert.Single(document.EnumerateContent()));
        Assert.Equal(3, element.Cells.RowCount);
        Assert.Equal(2, element.Cells.ColumnCount);
        Assert.Equal("columnHeader", element.Cells[0, 0]!.Role);
        Assert.Equal("Region", Text(element.Cells[0, 0]!.Content!));
        Assert.Null(element.Cells[1, 0]!.Role);
        Assert.Equal("10", Text(element.Cells[1, 1]!.Content!));
        Assert.Null(element.Cells[2, 1]!.Content);
        Assert.Equal(1, element.Cells[2, 1]!.RowSpan);
        Assert.Same(table, element.Content!.RawRepresentation);
        AdditionalPropertiesDictionary properties = element.Content.AdditionalProperties!;
        Assert.Equal("Totals", properties[OfficeIMOExtractionPropertyNames.TableTitle]);
        Assert.Equal(true, properties[OfficeIMOExtractionPropertyNames.TableTruncated]);
        Assert.Equal(5, properties[OfficeIMOExtractionPropertyNames.TableTotalRowCount]);
    }

    [Fact]
    public void MergedCellsLeaveTheCoveredPositionsWithoutACell() {
        var table = new ReaderTable {
            Columns = new[] { "Region", "Column 2" },
            Rows = new[] { new[] { "North", "10" }, new[] { "", "20" }, new[] { "South", "30" } },
            Location = new ReaderLocation { BlockIndex = 0 },
            MergedCells = new[] {
                new ReaderTableMergedCell { RowIndex = -1, ColumnSpan = 2 },
                new ReaderTableMergedCell { RowIndex = 0, RowSpan = 2 },
                // These overlap the cell above, cover text and lie outside the table.
                new ReaderTableMergedCell { RowIndex = 1, RowSpan = 2 },
                new ReaderTableMergedCell { RowIndex = 2, ColumnSpan = 2 },
                new ReaderTableMergedCell { RowIndex = 7, ColumnIndex = -3, RowSpan = int.MaxValue, ColumnSpan = int.MaxValue }
            }
        };
        OfficeDocumentReadResult result = Result(ReaderInputKind.Word);
        result.Tables = new[] { table };

        var element = Assert.IsType<ExtractionDocumentTableElement>(Assert.Single(result.ToExtractionDocument("doc").EnumerateContent()));

        Assert.Equal((1, 2), (element.Cells[0, 0]!.RowSpan, element.Cells[0, 0]!.ColumnSpan));
        Assert.Equal("columnHeader", element.Cells[0, 0]!.Role);
        Assert.Null(element.Cells[0, 1]);
        Assert.Equal((2, 1), (element.Cells[1, 0]!.RowSpan, element.Cells[1, 0]!.ColumnSpan));
        Assert.Equal("North", Text(element.Cells[1, 0]!.Content!));
        Assert.Null(element.Cells[2, 0]);
        Assert.Equal("20", Text(element.Cells[2, 1]!.Content!));
        Assert.Equal((1, 1), (element.Cells[3, 0]!.RowSpan, element.Cells[3, 0]!.ColumnSpan));
        Assert.Equal("30", Text(element.Cells[3, 1]!.Content!));
    }

    [Fact]
    public void IdenticalTablesInDifferentContainersAreBothKept() {
        static ReaderTable Copy(ReaderLocation location) => new ReaderTable {
            Columns = new[] { "Name" }, Rows = new IReadOnlyList<string>[] { new[] { "Bolt" } }, Location = location
        };
        OfficeDocumentReadResult result = Result(ReaderInputKind.Pdf);
        result.Tables = new[] {
            Copy(new ReaderLocation { PageNumber = 1, BlockIndex = 0, BlockAnchor = "page-1-table-0" }),
            Copy(new ReaderLocation { PageNumber = 2, BlockIndex = 0 })
        };

        ExtractionDocument document = result.ToExtractionDocument("doc");

        ExtractionDocumentTableElement[] tables = document.EnumerateContent().OfType<ExtractionDocumentTableElement>().ToArray();
        Assert.Equal(new int?[] { 1, 2 }, tables.Select(table => Assert.Single(table.Sources).Page.PageNumber).OrderBy(page => page).ToArray());
    }

    [Fact]
    public void TableBlocksWithoutAStructuredTableKeepTheirText() {
        ExtractionDocument document = Result(ReaderInputKind.Word, Block("table", "Name | Qty")).ToExtractionDocument("doc");

        var element = Assert.IsType<ExtractionDocumentTextElement>(Assert.Single(document.EnumerateContent()));
        Assert.Equal("table", element.Role);
        Assert.Equal("Name | Qty", Text(element));
    }

    [Fact]
    public void TablesAboveTheCellLimitBecomeTabSeparatedText() {
        OfficeDocumentReadResult result = Result(ReaderInputKind.Word);
        result.Tables = new[] {
            new ReaderTable {
                Columns = new[] { "A", "B" },
                Rows = new IReadOnlyList<string>[] { new[] { "1", "2" }, new[] { "3", "4", "5" } },
                Kind = "data", Truncated = true, TotalRowCount = 10,
                Location = new ReaderLocation { BlockIndex = 0 }
            },
            new ReaderTable {
                Columns = new[] { "Column 1" },
                Rows = new IReadOnlyList<string>[] { new[] { "" }, new[] { "value" } },
                Location = new ReaderLocation { BlockIndex = 1 }
            }
        };

        ExtractionDocument document = result.ToExtractionDocument("doc", new OfficeIMODocumentExtractionOptions { MaxTableCells = 1 });

        ExtractionDocumentTextElement[] elements = document.EnumerateContent().Cast<ExtractionDocumentTextElement>().ToArray();
        ExtractionDocumentTextElement element = elements[0];
        Assert.Equal("table", element.Role);
        Assert.Equal("A\tB\n1\t2\n3\t4\t5", Text(element));
        AdditionalPropertiesDictionary properties = element.Content!.AdditionalProperties!;
        Assert.Equal(true, properties[OfficeIMOExtractionPropertyNames.TableGridLimitExceeded]);
        Assert.Equal(3, properties[OfficeIMOExtractionPropertyNames.TableRowCount]);
        Assert.Equal(3, properties[OfficeIMOExtractionPropertyNames.TableColumnCount]);
        Assert.Equal("data", properties[OfficeIMOExtractionPropertyNames.TableKind]);
        Assert.Equal(true, properties[OfficeIMOExtractionPropertyNames.TableTruncated]);
        Assert.Equal(10, properties[OfficeIMOExtractionPropertyNames.TableTotalRowCount]);
        Assert.Equal("\nvalue", Text(Assert.Single(elements.Skip(1))));
    }

    [Fact]
    public void ImagesCarryPayloadAltTextAndOcrTextWithoutRepeatingTheOcrBlock() {
        byte[] png = { 137, 80, 78, 71, 13, 10, 26, 10 };
        OfficeDocumentBlock caption = Block("paragraph", "Figure follows");
        caption.Location.BlockAnchor = "image-anchor";
        OfficeDocumentBlock ocr = Block("ocr-text", "Scanned words");
        ocr.Id = "candidate-1-block";
        ocr.Recognition = new OfficeDocumentRecognitionEvidence(provider: "tesseract", confidence: 0.9);
        OfficeDocumentReadResult result = Result(ReaderInputKind.Word, caption, ocr);
        result.Assets = new[] {
            new OfficeDocumentAsset {
                Id = "asset-1", Kind = "image", MediaType = "image/png", FileName = "scan.png",
                AltText = "Scanned page", PayloadBytes = png, Width = 10, Height = 20,
                Location = new ReaderLocation { BlockAnchor = "image-anchor" }
            }
        };
        result.OcrCandidates = new[] { new OfficeDocumentOcrCandidate { Id = "candidate-1", Kind = "image", AssetId = "asset-1" } };

        ExtractionDocument document = result.ToExtractionDocument("doc", new OfficeIMODocumentExtractionOptions { IncludeAssetPayloads = true });

        ExtractionDocumentElement[] content = document.EnumerateContent().ToArray();
        Assert.Equal(2, content.Length);
        Assert.Equal("Figure follows", Text(content[0]));
        var image = Assert.IsType<ExtractionDocumentImageElement>(content[1]);
        Assert.Equal("Scanned page", image.AlternativeText);
        Assert.Equal("Scanned words", image.Text);
        var data = Assert.IsType<DataContent>(image.Content);
        Assert.Equal("image/png", data.MediaType);
        Assert.Equal(png, data.Data.ToArray());
        Assert.Equal("tesseract", data.AdditionalProperties![OfficeIMOExtractionPropertyNames.OcrProvider]);
        Assert.Equal(10, data.AdditionalProperties[OfficeIMOExtractionPropertyNames.ImageWidth]);
    }

    [Fact]
    public void ImageBlocksPairWithAssetsByAnchorBeforeOrder() {
        OfficeDocumentBlock first = Block("image", "First");
        first.Location.BlockAnchor = "img-a";
        OfficeDocumentBlock second = Block("image", "Second");
        second.Location.BlockAnchor = "img-b";
        OfficeDocumentReadResult result = Result(ReaderInputKind.Html, first, second);
        result.Assets = new[] {
            new OfficeDocumentAsset { Id = "b", Kind = "image", MediaType = "image/png", Location = new ReaderLocation { BlockAnchor = "img-b" } },
            new OfficeDocumentAsset { Id = "a", Kind = "image", MediaType = "image/png", Location = new ReaderLocation { BlockAnchor = "img-a" } }
        };

        ExtractionDocument document = result.ToExtractionDocument("doc");

        string?[] assetIds = document.EnumerateContent().Cast<ExtractionDocumentImageElement>()
            .Select(image => image.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.AssetId] as string).ToArray();
        Assert.Equal(new[] { "a", "b" }, assetIds);
    }

    [Fact]
    public void ImageAnchorsOnlyMatchWithinTheSamePage() {
        OfficeDocumentBlock first = Block("image", "First");
        first.Location.BlockAnchor = "x";
        first.Location.PageNumber = 1;
        OfficeDocumentBlock second = Block("image", "Second");
        second.Location.BlockAnchor = "x";
        second.Location.PageNumber = 2;
        OfficeDocumentReadResult result = Result(ReaderInputKind.Pdf, first, second);
        result.Assets = new[] {
            new OfficeDocumentAsset { Id = "page-1", Kind = "image", MediaType = "image/png", Location = new ReaderLocation { PageNumber = 1 } },
            new OfficeDocumentAsset { Id = "page-2", Kind = "image", MediaType = "image/png", Location = new ReaderLocation { PageNumber = 2, BlockAnchor = "x" } }
        };

        ExtractionDocument document = result.ToExtractionDocument("doc");

        ExtractionDocumentImageElement[] images = document.EnumerateContent().Cast<ExtractionDocumentImageElement>().ToArray();
        Assert.Equal(new[] { "page-1", "page-2" },
            images.Select(image => image.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.AssetId] as string));
        Assert.Equal(new[] { "First", "Second" }, images.Select(image => image.AlternativeText));
    }

    [Fact]
    public void ImagesOnAnotherPageAreNotPairedByOrder() {
        OfficeDocumentBlock block = Block("image", "Page one figure");
        block.Location.BlockAnchor = "x";
        block.Location.PageNumber = 1;
        OfficeDocumentReadResult result = Result(ReaderInputKind.Pdf, block);
        result.Assets = new[] {
            new OfficeDocumentAsset { Id = "page-2", Kind = "image", MediaType = "image/png", Location = new ReaderLocation { PageNumber = 2, BlockAnchor = "x" } }
        };

        ExtractionDocument document = result.ToExtractionDocument("doc");

        ExtractionDocumentImageElement image = Assert.Single(document.EnumerateContent().OfType<ExtractionDocumentImageElement>());
        Assert.Equal("page-2", image.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.AssetId]);
        Assert.NotEqual("Page one figure", image.AlternativeText);
    }

    [Fact]
    public void ImagePayloadsCanBeLeftOut() {
        OfficeDocumentReadResult result = Result(ReaderInputKind.Word);
        result.Assets = new[] { new OfficeDocumentAsset { Id = "a", Kind = "image", MediaType = "image/png", PayloadBytes = new byte[] { 1 } } };

        ExtractionDocument document = result.ToExtractionDocument("doc", new OfficeIMODocumentExtractionOptions { IncludeAssetPayloads = false });

        var image = Assert.IsType<ExtractionDocumentImageElement>(Assert.Single(document.EnumerateContent()));
        Assert.IsNotType<DataContent>(image.Content);
        Assert.Equal("a", image.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.AssetId]);
    }

    [Fact]
    public void PdfPagesBecomeFramesAndRegionsBecomeBottomLeftPolygons() {
        OfficeDocumentBlock heading = Block("heading", "Title", level: 1);
        heading.Location.PageNumber = 1;
        heading.Region = new OfficeDocumentRegion { X = 10, Y = 700, Width = 200, Height = 0 };
        OfficeDocumentBlock figure = Block("paragraph", "Boxed");
        figure.Location.PageNumber = 1;
        figure.Region = new OfficeDocumentRegion { X = 10, Y = 600, Width = 100, Height = 50 };
        OfficeDocumentReadResult result = Result(ReaderInputKind.Pdf, heading, figure);
        result.Pages = new[] {
            new OfficeDocumentPage { Number = 1, Width = 612, Height = 792 },
            new OfficeDocumentPage { Number = 2, Width = 612, Height = 792 }
        };

        ExtractionDocument document = result.ToExtractionDocument("doc");

        Assert.Equal(new[] { "page-1", "page-2" }, document.SourcePages.Select(page => page.Identifier).ToArray());
        ExtractionDocumentSourcePage first = document.SourcePages[0];
        Assert.Equal(1, first.PageNumber);
        Assert.Equal(new ExtractionDocumentPageDimensions(612, 792), first.Dimensions);
        Assert.Equal(ExtractionDocumentCoordinateUnit.Point, first.CoordinateUnit);
        Assert.Equal(ExtractionDocumentCoordinateOrigin.BottomLeft, first.CoordinateOrigin);

        ExtractionDocumentElement[] content = document.EnumerateContent().ToArray();
        ExtractionDocumentSourceReference baseline = Assert.Single(content[0].Sources);
        Assert.Same(first, baseline.Page);
        Assert.Empty(baseline.Polygon);
        Assert.Equal(
            new[] { new ExtractionDocumentPoint(10, 650), new ExtractionDocumentPoint(110, 650), new ExtractionDocumentPoint(110, 600), new ExtractionDocumentPoint(10, 600) },
            Assert.Single(content[1].Sources).Polygon.ToArray());
    }

    [Fact]
    public void PdfFramesReportTheirCoordinateSystemWithoutKnownDimensions() {
        OfficeDocumentBlock block = Block("paragraph", "Boxed");
        block.Location.PageNumber = 3;
        block.Region = new OfficeDocumentRegion { X = 0, Y = 0, Width = 10, Height = 10 };

        ExtractionDocument document = Result(ReaderInputKind.Pdf, block).ToExtractionDocument("doc");

        ExtractionDocumentSourcePage page = Assert.Single(document.SourcePages);
        Assert.Null(page.Dimensions);
        Assert.Equal(ExtractionDocumentCoordinateUnit.Point, page.CoordinateUnit);
        Assert.Equal(ExtractionDocumentCoordinateOrigin.BottomLeft, page.CoordinateOrigin);
        Assert.Equal(4, Assert.Single(Assert.Single(document.EnumerateContent()).Sources).Polygon.Count);
    }

    [Fact]
    public void SheetAndSlideLocationsBecomeFramesAndProperties() {
        OfficeDocumentBlock cell = Block("paragraph", "Cell text");
        cell.Location.Sheet = "Budget";
        cell.Location.A1Range = "B2:C4";
        OfficeDocumentBlock slide = Block("paragraph", "Slide text");
        slide.Location.Slide = 3;

        ExtractionDocument document = Result(ReaderInputKind.Unknown, cell, slide).ToExtractionDocument("doc");

        // Content in different containers has no shared order, so look elements up by text.
        ExtractionDocumentElement cellElement = document.EnumerateContent().Single(element => Text(element) == "Cell text");
        ExtractionDocumentElement slideElement = document.EnumerateContent().Single(element => Text(element) == "Slide text");
        ExtractionDocumentSourcePage sheet = Assert.Single(cellElement.Sources).Page;
        Assert.Equal("sheet-Budget", sheet.Identifier);
        Assert.Null(sheet.PageNumber);
        Assert.Null(sheet.CoordinateUnit);
        Assert.Equal("B2:C4", cellElement.Content!.AdditionalProperties![OfficeIMOExtractionPropertyNames.CellRange]);
        ExtractionDocumentSourcePage slideFrame = Assert.Single(slideElement.Sources).Page;
        Assert.Equal("slide-3", slideFrame.Identifier);
        Assert.Equal(3, slideFrame.PageNumber);
        Assert.Equal(2, document.SourcePages.Count);
    }

    [Fact]
    public void DocumentMetadataLinksFormsAndRawResultAreKept() {
        OfficeDocumentReadResult result = Result(ReaderInputKind.Pdf, Block("paragraph", "Body"));
        result.Source.Title = "Annual report";
        result.Source.Author = "Finance";
        result.Metadata = new[] { new OfficeDocumentMetadataEntry { Category = "custom", Name = "Department", Value = "Sales" } };
        result.Links = new[] { new OfficeDocumentLink { Kind = "uri", Text = "site", Uri = "https://example.test/" } };
        result.Forms = new[] { new OfficeDocumentFormField { Kind = "text", Name = "Name", Value = "Ada", IsRequired = true } };

        ExtractionDocument document = result.ToExtractionDocument("report.pdf");

        Assert.Equal("report.pdf", document.Identifier);
        Assert.Same(result, document.RawRepresentation);
        Assert.Equal("Annual report", document.Metadata["title"]);
        Assert.Equal("Finance", document.Metadata["author"]);
        Assert.Equal("Sales", document.Metadata["custom.Department"]);
        Assert.Equal("Pdf", document.Metadata[OfficeIMOExtractionPropertyNames.InputKind]);
        var link = Assert.Single(Assert.IsType<List<Dictionary<string, object?>>>(document.Metadata[OfficeIMOExtractionPropertyNames.Links]));
        Assert.Equal("https://example.test/", link["uri"]);
        var field = Assert.Single(Assert.IsType<List<Dictionary<string, object?>>>(document.Metadata[OfficeIMOExtractionPropertyNames.FormFields]));
        Assert.Equal("Ada", field["value"]);
        Assert.Equal(true, field["required"]);
    }

    internal static string Text(ExtractionDocumentElement element) =>
        Assert.IsType<TextContent>(Assert.IsType<ExtractionDocumentTextElement>(element).Content).Text;

    private static OfficeDocumentReadResult Result(ReaderInputKind kind, params OfficeDocumentBlock[] blocks) {
        for (int i = 0; i < blocks.Length; i++) {
            if (string.IsNullOrEmpty(blocks[i].Id)) blocks[i].Id = "block-" + i;
            blocks[i].Location.BlockIndex = i;
        }
        return new OfficeDocumentReadResult { Kind = kind, Blocks = blocks };
    }

    private static OfficeDocumentBlock Block(string kind, string text, int? level = null) =>
        new OfficeDocumentBlock { Kind = kind, Text = text, Level = level };
}
