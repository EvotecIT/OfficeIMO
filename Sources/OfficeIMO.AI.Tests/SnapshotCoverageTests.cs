using System.Text.Json;
using OfficeIMO.Reader;
using Xunit;

namespace OfficeIMO.AI.Tests;

public sealed class SnapshotCoverageTests {
    [Theory]
    [InlineData("page")]
    [InlineData("block")]
    [InlineData("chunk")]
    [InlineData("table")]
    [InlineData("image")]
    public async Task PageBudgetCountsDistinctPagesAcrossEveryEvidenceOwner(string owner) {
        var source = new OfficeDocumentReadResult();
        var location = new ReaderLocation { PageNumber = 501 };
        switch (owner) {
            case "page": source.Pages = new[] { new OfficeDocumentPage { Number = 501 } }; break;
            case "block": source.Blocks = new[] { new OfficeDocumentBlock { Text = "selected page", Location = location } }; break;
            case "chunk": source.Chunks = new[] { new ReaderChunk { Text = "selected page", Location = location } }; break;
            case "table": source.Tables = new[] { new ReaderTable { Columns = new[] { "Item" }, Rows = new[] { new[] { "selected page" } }, Location = location } }; break;
        }
        var images = owner == "image" ? new[] { new OfficeAIImage("scan", 501, "image/png", new byte[] { 1 }, 1, 1) } : Array.Empty<OfficeAIImage>();
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, source, images, new() { MaxPages = 1 });
        Assert.Equal(501, Assert.Single(document.Pages));
        Assert.All(document.Evidence, item => Assert.Equal(501, item.PageNumber));
        if (owner != "image") {
            var executor = new Capture();
            var result = await new OfficeAIEngine(executor).RunAsync(document,
                new() { Instruction = "Read selected page", Pages = new[] { 501 }, Limits = new() { MaxPages = 1 } });
            Assert.Equal(document.Evidence.Select(item => item.Id), result.ProcessedEvidenceIds);
        }
        source.Pages = source.Pages.Concat(new[] { new OfficeDocumentPage { Number = 502 } }).ToArray();
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficeAIDocument.FromReadResult(new byte[] { 1 }, source, images, new() { MaxPages = 1 }));
        var larger = OfficeAIDocument.FromReadResult(new byte[] { 1 }, source, images, new() { MaxPages = 2 });
        await Assert.ThrowsAsync<ArgumentException>(() => new OfficeAIEngine(new Capture()).RunAsync(larger,
            new() { Instruction = "Read", Limits = new() { MaxPages = 1 } }));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InterleavedTablesStayBetweenTheirSourceParagraphsBeforeIdsAreAssigned(bool roundTrip) {
        var source = new OfficeDocumentReadResult {
            Blocks = new[] {
                new OfficeDocumentBlock { Text = "After", Location = new() { PageNumber = 1, SourceBlockIndex = 3 } },
                new OfficeDocumentBlock { Text = "Before", Location = new() { PageNumber = 1, SourceBlockIndex = 1 } }
            },
            Tables = new[] { new ReaderTable { Columns = new[] { "Count" }, Rows = new[] { new[] { "12" } },
                Location = new() { PageNumber = 1, SourceBlockIndex = 2 } } }
        };
        var restored = roundTrip ? OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source)) : source;
        var snapshot = OfficeAIDocument.FromReadResult(new byte[] { 1 }, restored);
        Assert.Equal(new[] { "Before", "Count", "Count: 12", "After" }, snapshot.Evidence.Select(item => item.Text));
        Assert.Equal(new[] { "e1", "e2", "e3", "e4" }, snapshot.Evidence.Select(item => item.Id));
        Assert.Equal(new[] { "After", "Before" }, source.Blocks.Select(block => block.Text));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EqualTablesRetainOccurrenceCountsAndPageOnlyContent(bool roundTrip) {
        ReaderTable Table(int? page = null) => new() { Columns = new[] { "Item" }, Rows = new[] { new[] { "Widget" } },
            Location = page.HasValue ? new ReaderLocation { PageNumber = page } : null };
        var first = Table();
        var second = Table();
        var source = new OfficeDocumentReadResult { Tables = new[] { first, second }, Pages = new[] {
            new OfficeDocumentPage { Number = 3, Tables = new[] { roundTrip ? Table(3) : first } },
            new OfficeDocumentPage { Number = 5, Tables = new[] { roundTrip ? Table(5) : second } },
            new OfficeDocumentPage { Number = 7, Tables = new[] { Table() } }
        } };
        var restored = roundTrip ? OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source)) : source;
        var snapshot = OfficeAIDocument.FromReadResult(new byte[] { 1 }, restored);
        Assert.Equal(new int?[] { 3, 3, 5, 5, 7, 7 }, snapshot.Evidence.Select(item => item.PageNumber));
        Assert.Null(first.Location);
        Assert.Null(second.Location);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void LocationlessTableProjectionsKeepOnePagedObservationAfterTransport(bool roundTrip) {
        var table = new ReaderTable { Columns = new[] { "Item" }, Rows = new[] { new[] { "Widget" } } };
        var source = new OfficeDocumentReadResult { Tables = new[] { table },
            Pages = new[] { new OfficeDocumentPage { Number = 3, Tables = new[] { table } } } };
        var restored = roundTrip ? OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source)) : source;
        var snapshot = OfficeAIDocument.FromReadResult(new byte[] { 1 }, restored);
        Assert.Equal(2, snapshot.Evidence.Count);
        Assert.All(snapshot.Evidence, item => Assert.Equal(3, item.PageNumber));
        Assert.Null(table.Location);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task TransportedBlockIdentityRetainsPageFallbackAndSelection(bool useAnchor) {
        var first = new OfficeDocumentBlock { Id = useAnchor ? "" : "first", Text = "First page",
            Location = new() { BlockAnchor = useAnchor ? "first-anchor" : null } };
        var second = new OfficeDocumentBlock { Id = "second", Text = "Second page", Location = new() { PageNumber = 2 } };
        var source = new OfficeDocumentReadResult { Blocks = new[] { second, first }, Pages = new[] {
            new OfficeDocumentPage { Number = 1, Blocks = new[] { first } }
        } };
        var restored = OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source));
        var captured = OfficeAIDocument.FromReadResult(new byte[] { 1 }, restored);
        Assert.Equal(new[] { "First page", "Second page" }, captured.Evidence.Select(item => item.Text));
        Assert.Equal(new int?[] { 1, 2 }, captured.Evidence.Select(item => item.PageNumber));
        var executor = new Capture();
        await new OfficeAIEngine(executor).RunAsync(captured, new() { Instruction = "Read", Pages = new[] { 1 } });
        string input = Assert.Single(executor.Requests).InputJson;
        Assert.Contains("First page", input);
        Assert.DoesNotContain("Second page", input);
        Assert.Null(first.Location.PageNumber);
        Assert.Null(restored.Blocks.Single(item => item.Text == "First page").Location.PageNumber);
    }

    [Fact]
    public void AnonymousRepeatedBlocksRemainSeparateWhileStableAnchorsAreDeduplicated() {
        var first = new OfficeDocumentBlock { Text = "Repeat", Location = new() { PageNumber = 1 } };
        var second = new OfficeDocumentBlock { Text = "Repeat", Location = new() { PageNumber = 1 } };
        var anchored = new OfficeDocumentBlock { Text = "Anchored", Location = new() { PageNumber = 1, BlockAnchor = "a" } };
        var anchoredCopy = new OfficeDocumentBlock { Text = "Anchored", Location = new() { PageNumber = 1, BlockAnchor = "a" } };
        var source = new OfficeDocumentReadResult { Blocks = new[] { first, second, anchored },
            Pages = new[] { new OfficeDocumentPage { Number = 1, Blocks = new[] { first, anchoredCopy } } } };
        Assert.Equal(new[] { "Repeat", "Repeat", "Anchored" }, source.EnumerateBlocks().Select(block => block.Text));
        Assert.Equal(3, OfficeAIDocument.FromReadResult(new byte[] { 1 }, source).Evidence.Count);
    }

    [Fact]
    public void JsonRoundTripKeepsOneObservationPerLogicalBlockAndRetainsPageOnlyContent() {
        var shared = new OfficeDocumentBlock { Id = "shared", Text = "Shared", Location = new() { PageNumber = 1 } };
        var pageOnly = new OfficeDocumentBlock { Id = "page-only", Text = "Page only", Location = new() { PageNumber = 1 } };
        var source = new OfficeDocumentReadResult { Blocks = new[] { shared }, Pages = new[] {
            new OfficeDocumentPage { Number = 1, Blocks = new[] { shared, pageOnly } }
        } };
        var restored = OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source));
        var captured = OfficeAIDocument.FromReadResult(new byte[] { 1 }, restored, limits: new() { MaxDocumentBlocks = 2 });
        Assert.Equal(new[] { "shared", "page-only" }, captured.Evidence.Select(item => item.SourceBlockId));
        Assert.Equal(2, restored.EnumerateBlocks().Count());
    }

    [Fact]
    public void WorksheetsKeepSourceContainerOrderAndSortPositionsWithinEachSheet() {
        OfficeDocumentBlock Block(string sheet, int index) => new() { Id = sheet + index, Text = sheet + index,
            Location = new() { Sheet = sheet, SourceBlockIndex = index } };
        var z2 = Block("Z", 2); var z1 = Block("Z", 1); var a1 = Block("A", 1);
        var source = new OfficeDocumentReadResult { Blocks = new[] { z2, a1, z1 }, Pages = new[] {
            new OfficeDocumentPage { Name = "Z", Location = new() { Sheet = "Z" }, Blocks = new[] { z2, z1 } },
            new OfficeDocumentPage { Name = "A", Location = new() { Sheet = "A" }, Blocks = new[] { a1 } }
        } };
        Assert.Equal(new[] { "Z1", "Z2", "A1" }, source.EnumerateBlocks().Select(block => block.Id));
        Assert.Equal(new[] { "Z1", "Z2", "A1" }, OfficeAIDocument.FromReadResult(new byte[] { 1 }, source).Evidence.Select(item => item.Text));
    }

    [Fact]
    public async Task UntitledTableRowsRetainTheirOriginalSectionPlaceholderAnchors() {
        OfficeDocumentBlock Block(string id, string text, string? anchor = null) => new() {
            Id = id, Kind = anchor is null ? "heading" : "table", Text = text, Location = new() { PageNumber = 1, BlockAnchor = anchor }
        };
        ReaderTable Table(string anchor) => new() { Location = new() { PageNumber = 1, BlockAnchor = anchor },
            Columns = new[] { "Count" }, Rows = new[] { new[] { "12" } } };
        var source = new OfficeDocumentReadResult {
            Blocks = new[] { Block("north", "North"), Block("north-table", "Detected table", "north-anchor"),
                Block("south", "South"), Block("south-table", "Detected table", "south-anchor") },
            Tables = new[] { Table("north-anchor"), Table("south-anchor") }
        };
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, source);
        var executor = new Capture();
        await new OfficeAIEngine(executor).RunAsync(document, new() { Operation = OfficeAIOperation.Parse, Instruction = "Read each regional table" });
        using var input = JsonDocument.Parse(Assert.Single(executor.Requests).InputJson);
        var evidence = input.RootElement.GetProperty("evidence").EnumerateArray().ToArray();
        foreach (string region in new[] { "north", "south" }) {
            var placeholder = Assert.Single(evidence, item => item.GetProperty("sourceBlockId").GetString() == region + "-table");
            var row = Assert.Single(evidence, item => item.GetProperty("kind").GetString() == "table-row"
                && item.GetProperty("sourceAnchor").GetString() == region + "-anchor");
            Assert.Equal(placeholder.GetProperty("sourceAnchor").GetString(), row.GetProperty("sourceAnchor").GetString());
        }
        source.Tables[0].Location!.BlockAnchor = "changed";
        Assert.Contains(document.Evidence, item => item.Kind == "table-row" && item.SourceAnchor == "north-anchor");
        Assert.NotEqual(document.SnapshotHash, OfficeAIDocument.FromReadResult(new byte[] { 1 }, source).SnapshotHash);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PageScopedBlocksSortBeforeLaterAggregatePagesWithoutMutatingReaderObjects(bool nullLocation) {
        var first = new OfficeDocumentBlock { Id = "first", Text = "FIRST" };
        if (nullLocation) first.Location = null!;
        var originalLocation = first.Location;
        var second = new OfficeDocumentBlock { Id = "second", Text = "SECOND", Location = new() { PageNumber = 2 } };
        var source = new OfficeDocumentReadResult { Blocks = new[] { second }, Pages = new[] {
            new OfficeDocumentPage { Number = 1, Blocks = new[] { first } },
            new OfficeDocumentPage { Number = 2, Blocks = new[] { second } }
        } };
        Assert.Equal(new[] { "first", "second" }, source.EnumerateBlocks().Select(block => block.Id));
        var captured = OfficeAIDocument.FromReadResult(new byte[] { 1 }, source);
        Assert.Equal(new[] { "first", "second" }, captured.Evidence.Select(item => item.SourceBlockId));
        Assert.Equal(new int?[] { 1, 2 }, captured.Evidence.Select(item => item.PageNumber));
        Assert.Same(originalLocation, first.Location);
        Assert.Null(first.Location?.PageNumber);
        Assert.Equal(captured.SnapshotHash, OfficeAIDocument.FromReadResult(new byte[] { 1 }, source).SnapshotHash);
    }

    [Fact]
    public async Task NamedTablesAndHeaderOnlyTablesKeepTheirIdentityAndSourceContext() {
        ReaderTable Table(string title, bool row) => new() { Title = title, Columns = new[] { "Item", "Count" },
            Rows = row ? new[] { new[] { "Pencil", "12" } } : Array.Empty<string[]>() };
        var source = new OfficeDocumentReadResult { Tables = new[] { Table("North", true), Table("South", true), Table("West", false) } };
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, source);
        Assert.Equal(5, document.Evidence.Count);
        Assert.Equal(new[] { "table", "table-row", "table", "table-row", "table" }, document.Evidence.Select(item => item.Kind));
        Assert.Equal("North\nItem | Count", document.Evidence[0].Text);
        Assert.Equal("North\nItem: Pencil | Count: 12", document.Evidence[1].Text);
        Assert.StartsWith("South\n", document.Evidence[3].Text);
        Assert.Equal("West\nItem | Count", document.Evidence[4].Text);
        Assert.Equal(new[] { "table-1", "table-1-row-1", "table-2", "table-2-row-1", "table-3" }, document.Evidence.Select(item => item.SourceBlockId));
        var executor = new Capture();
        await new OfficeAIEngine(executor).RunAsync(document, new() { Operation = OfficeAIOperation.Parse, Instruction = "Read all tables" });
        using var input = JsonDocument.Parse(Assert.Single(executor.Requests).InputJson);
        Assert.Equal(document.Evidence.Select(item => item.SourceBlockId), input.RootElement.GetProperty("evidence").EnumerateArray()
            .Select(item => item.GetProperty("sourceBlockId").GetString()));
        source.Tables[0].Title = "changed";
        Assert.StartsWith("North\n", document.Evidence[0].Text);
        Assert.NotEqual(document.SnapshotHash, OfficeAIDocument.FromReadResult(new byte[] { 1 }, source).SnapshotHash);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficeAIDocument.FromReadResult(new byte[] { 1 }, source, limits: new() { MaxDocumentBlocks = 4 }));
    }

    [Fact]
    public async Task EmptyPagesWithLocationOnlyRetainCoverageSelectionHashAndBounds() {
        var source = new OfficeDocumentReadResult {
            Pages = new[] {
                new OfficeDocumentPage { Number = 1, Blocks = new[] { new OfficeDocumentBlock { Text = "readable" } } },
                new OfficeDocumentPage { Location = new() { PageNumber = 2 } }
            }
        };
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, source);
        Assert.Equal(new[] { 1, 2 }, document.Pages);
        var executor = new Capture();
        var engine = new OfficeAIEngine(executor);
        var result = await engine.RunAsync(document, new() { Instruction = "Read" });
        Assert.Equal(OfficeAIResultStatus.Partial, result.Status);
        Assert.Equal(2, Assert.Single(result.EmptyPages));
        var selected = await engine.RunAsync(document, new() { Instruction = "Read", Pages = new[] { 2 } });
        Assert.Equal(2, Assert.Single(selected.EmptyPages));
        Assert.Single(executor.Requests);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficeAIDocument.FromReadResult(new byte[] { 1 }, source, limits: new() { MaxPages = 1 }));
        source.Pages = source.Pages.Take(1).ToArray();
        Assert.NotEqual(document.SnapshotHash, OfficeAIDocument.FromReadResult(new byte[] { 1 }, source).SnapshotHash);
    }

    [Fact]
    public async Task MixedReaderOwnersReachInferenceAndRetainPageProvenance() {
        var shared = new OfficeDocumentBlock { Id = "shared", Text = "aggregate" };
        var pageOnly = new OfficeDocumentBlock { Id = "page-only", Text = "page" };
        ReaderTable Table(string value) => new() { Columns = new[] { "Item" }, Rows = new[] { new[] { value } } };
        var aggregateTable = Table("aggregate table");
        var source = new OfficeDocumentReadResult {
            Blocks = new[] { shared }, Tables = new[] { aggregateTable },
            Pages = new[] { new OfficeDocumentPage { Number = 2, Blocks = new[] { shared, pageOnly }, Tables = new[] { aggregateTable, Table("page table") } } },
            Chunks = new[] { new ReaderChunk { Location = new() { PageNumber = 3 }, Tables = new[] { Table("chunk table") } } }
        };
        Assert.Equal(2, source.EnumerateBlocks().Count());
        Assert.Equal(3, source.EnumerateTables().Count());
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, source);
        Assert.Equal(8, document.Evidence.Count);
        Assert.Equal(new int?[] { 2, 2, 2, 2, 2, 2, 3, 3 }, document.Evidence.Select(item => item.PageNumber));
        Assert.Equal(new[] { 2, 3 }, document.Pages);
        var executor = new Capture();
        var result = await new OfficeAIEngine(executor).RunAsync(document, new() { Instruction = "Read all observations" });
        Assert.Equal(document.Evidence.Select(item => item.Id), result.ProcessedEvidenceIds);
        using var input = JsonDocument.Parse(Assert.Single(executor.Requests).InputJson);
        Assert.Equal(8, input.RootElement.GetProperty("evidence").GetArrayLength());
        pageOnly.Text = "changed";
        Assert.Contains(document.Evidence, item => item.Text == "page");
        Assert.NotEqual(document.SnapshotHash, OfficeAIDocument.FromReadResult(new byte[] { 1 }, source).SnapshotHash);
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficeAIDocument.FromReadResult(new byte[] { 1 }, source,
            limits: new() { MaxDocumentBlocks = 4 }));
    }

    [Fact]
    public async Task MultipleImagesOnOnePageUseTheirOwnCountBudget() {
        var images = new[] {
            new OfficeAIImage("first", 1, "image/png", new byte[] { 1 }, 1, 1),
            new OfficeAIImage("second", 1, "image/png", new byte[] { 2 }, 1, 1)
        };
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, new(), images,
            new() { MaxPages = 1, MaxDocumentImages = 2 });
        Assert.Equal(2, document.Images.Count);
        Assert.Equal(1, Assert.Single(document.Pages));
        var executor = new Capture();
        await Assert.ThrowsAsync<ArgumentException>(() => new OfficeAIEngine(executor).RunAsync(document,
            new() { Instruction = "Read", Limits = new() { MaxDocumentImages = 1 } }));
        Assert.Empty(executor.Requests);
        Assert.Throws<ArgumentException>(() => OfficeAIDocument.FromReadResult(new byte[] { 1 }, new(), images,
            new() { MaxPages = 1, MaxDocumentImages = 1 }));
    }

    [Theory]
    [InlineData("sheet", false)]
    [InlineData("sheet", true)]
    [InlineData("slide", false)]
    [InlineData("slide", true)]
    public async Task SheetAndSlideOrdinalsDoNotInventEmptyPdfPages(string kind, bool roundTrip) {
        var source = new OfficeDocumentReadResult { Pages = new[] {
            new OfficeDocumentPage { Number = 7, Name = "Inventory", Location = new() { SourceBlockKind = kind },
                Blocks = new[] { new OfficeDocumentBlock { Text = "readable" } },
                Tables = new[] { new ReaderTable { Columns = new[] { "Count" }, Rows = new[] { new[] { "42" } } } } },
            new OfficeDocumentPage { Number = 8, Location = new() { SourceBlockKind = kind } }
        } };
        var reader = roundTrip ? OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source)) : source;
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, reader, limits: new() { MaxPages = 1 });
        Assert.Empty(document.Pages);
        Assert.Equal(3, document.Evidence.Count);
        Assert.All(document.Evidence, item => Assert.Null(item.PageNumber));
        var executor = new Capture();
        var result = await new OfficeAIEngine(executor).RunAsync(document, new() { Instruction = "Read all observations" });
        Assert.Empty(result.EmptyPages);
        Assert.Equal(document.Evidence.Select(item => item.Id), result.ProcessedEvidenceIds);
        await Assert.ThrowsAsync<ArgumentException>(() => new OfficeAIEngine(executor).RunAsync(document,
            new() { Instruction = "Read page", Pages = new[] { 7 } }));
        Assert.Single(executor.Requests);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FileLocalPositionsDoNotInterleaveAiEvidence(bool roundTrip) {
        var source = new OfficeDocumentReadResult { Blocks = new[] { "z.txt", "a.txt" }.SelectMany(path =>
            Enumerable.Range(1, 3).Select(position => new OfficeDocumentBlock { Id = path + position, Text = path + position,
                Location = new() { Path = path, SourceBlockIndex = position } })).ToArray() };
        var reader = roundTrip ? OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source)) : source;
        var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, reader);
        string[] expected = { "z.txt1", "z.txt2", "z.txt3", "a.txt1", "a.txt2", "a.txt3" };
        Assert.Equal(expected, document.Evidence.Select(item => item.Text));
        var executor = new Capture();
        await new OfficeAIEngine(executor).RunAsync(document, new() { Instruction = "Read in order" });
        using var input = JsonDocument.Parse(Assert.Single(executor.Requests).InputJson);
        Assert.Equal(expected, input.RootElement.GetProperty("evidence").EnumerateArray().Select(item => item.GetProperty("text").GetString()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PageAndChunkTableCopiesProduceOneSetOfEvidenceAfterTransport(bool aggregate) {
        var tables = Enumerable.Range(0, 4).Select(_ => new ReaderTable { Location = null,
            Columns = new[] { "Count" }, Rows = new[] { new[] { "42" } } }).ToArray();
        var source = new OfficeDocumentReadResult {
            Tables = aggregate ? tables : Array.Empty<ReaderTable>(),
            Pages = Enumerable.Range(1, 2).Select(page => new OfficeDocumentPage { Number = page,
                Tables = tables.Skip((page - 1) * 2).Take(2).ToArray() }).ToArray(),
            Chunks = Enumerable.Range(1, 2).Select(page => new ReaderChunk { Location = new() { PageNumber = page, SourceBlockIndex = page * 2 },
                Tables = tables.Skip((page - 1) * 2).Take(2).ToArray() }).ToArray()
        };
        string? snapshot = null;
        foreach (bool roundTrip in new[] { false, true }) {
            var reader = roundTrip ? OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source)) : source;
            var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, reader);
            Assert.Equal(8, document.Evidence.Count);
            Assert.Equal(new int?[] { 1, 1, 1, 1, 2, 2, 2, 2 }, document.Evidence.Select(item => item.PageNumber));
            snapshot ??= document.SnapshotHash;
            Assert.Equal(snapshot, document.SnapshotHash);
            var executor = new Capture();
            var result = await new OfficeAIEngine(executor).RunAsync(document, new() { Instruction = "Read tables" });
            Assert.Equal(8, result.ProcessedEvidenceIds.Count);
            using var input = JsonDocument.Parse(Assert.Single(executor.Requests).InputJson);
            Assert.Equal(8, input.RootElement.GetProperty("evidence").GetArrayLength());
        }
    }

    [Theory]
    [InlineData("aggregate")]
    [InlineData("page")]
    [InlineData("both")]
    public async Task ChunkCoordinatesRemainAvailableToPageScopedInferenceAfterTransport(string owner) {
        var tables = Enumerable.Range(0, 4).Select(_ => new ReaderTable {
            Columns = new[] { "Count" }, Rows = new[] { new[] { "42" } }
        }).ToArray();
        var source = new OfficeDocumentReadResult {
            Tables = owner != "page" ? tables : Array.Empty<ReaderTable>(),
            Pages = owner != "aggregate" ? Enumerable.Range(1, 2).Select(page => new OfficeDocumentPage {
                Number = page, Tables = tables.Skip((page - 1) * 2).Take(2).ToArray()
            }).ToArray() : Array.Empty<OfficeDocumentPage>(),
            Chunks = Enumerable.Range(1, 2).Select(page => new ReaderChunk { Location = new() { PageNumber = page, SourceBlockIndex = page * 2 },
                Tables = tables.Skip((page - 1) * 2).Take(2).ToArray() }).ToArray()
        };
        string? snapshotHash = null;
        foreach (bool roundTrip in new[] { false, true }) {
            var reader = roundTrip ? OfficeDocumentReadResult.Parse(OfficeDocumentReadResultJson.ToJson(source)) : source;
            var document = OfficeAIDocument.FromReadResult(new byte[] { 1 }, reader);
            Assert.Equal(new int?[] { 1, 1, 2, 2 }, reader.EnumerateTables().Select(table => table.Location!.PageNumber));
            Assert.Equal(new int?[] { 2, 2, 4, 4 }, reader.EnumerateTables().Select(table => table.Location!.SourceBlockIndex));
            Assert.Equal(8, document.Evidence.Count);
            snapshotHash ??= document.SnapshotHash;
            Assert.Equal(snapshotHash, document.SnapshotHash);
            var executor = new Capture();
            var result = await new OfficeAIEngine(executor).RunAsync(document, new() { Instruction = "Read page two", Pages = new[] { 2 } });
            Assert.Equal(4, result.ProcessedEvidenceIds.Count);
            using var input = JsonDocument.Parse(Assert.Single(executor.Requests).InputJson);
            Assert.All(input.RootElement.GetProperty("evidence").EnumerateArray(), item => Assert.Equal(2, item.GetProperty("page").GetInt32()));
        }
        Assert.All(tables, table => Assert.Null(table.Location));
    }

    private sealed class Capture : IOfficeAIExecutor {
        public OfficeAIExecutionProfile Profile { get; } = new() { Id = "fixture", Provider = "fixture", Model = "fixture", IsLocal = true };
        public List<OfficeAIExecutionRequest> Requests { get; } = new();
        public Task<OfficeAIExecutionResponse> ExecuteAsync(OfficeAIExecutionRequest request, CancellationToken cancellationToken = default) {
            Requests.Add(request);
            return Task.FromResult(new OfficeAIExecutionResponse("{\"claims\":[],\"fields\":[],\"blocks\":[],\"tables\":[]}"));
        }
    }
}
