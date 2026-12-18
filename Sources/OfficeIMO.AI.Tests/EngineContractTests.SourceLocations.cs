using System.Text.Json;
using OfficeIMO.Reader;
using Xunit;

namespace OfficeIMO.AI.Tests;

public sealed partial class EngineContractTests {
    [Fact]
    public async Task CitationsRetainImmutableSheetAndTableRowCoordinates() {
        var location = new ReaderLocation { Path = "book.xlsx", Sheet = "Invoices", A1Range = "A2:B3", TableIndex = 0, SourceBlockIndex = 2 };
        var result = new OfficeDocumentReadResult {
            Kind = ReaderInputKind.Excel, Source = new() { Path = "book.xlsx" },
            Tables = [new() { Columns = ["Name", "Amount"], Rows = [["Alpha", "42"], ["Beta", "7"]], Location = location }]
        };
        var document = OfficeAIDocument.FromReadResult([1], result);
        location.Path = "mutated.xlsx"; location.Sheet = "Mutated"; location.A1Range = "Z99";
        var executor = new Executor(Field("42", "e2"));
        var answer = await new OfficeAIEngine(executor).RunAsync(document, Request() with {
            Operation = OfficeAIOperation.ExtractFields, Fields = [new("amount", OfficeAIFieldType.Integer)]
        });
        var citation = Assert.Single(Assert.Single(answer.Fields).Citations);
        Assert.Equal("book.xlsx", citation.SourceLocation!.Path);
        Assert.Equal("Invoices", citation.SourceLocation.Sheet);
        Assert.Equal("A2:B3", citation.SourceLocation.A1Range);
        Assert.Equal(0, citation.SourceLocation.TableIndex);
        Assert.Equal(1, citation.SourceLocation.TableRowNumber);
        using var request = JsonDocument.Parse(Assert.Single(executor.Requests).InputJson);
        var source = request.RootElement.GetProperty("evidence")[1].GetProperty("sourceLocation");
        Assert.Equal("Invoices", source.GetProperty("Sheet").GetString());
        Assert.Equal(1, source.GetProperty("TableRowNumber").GetInt32());
        var restored = JsonSerializer.Deserialize<OfficeAIResult>(JsonSerializer.Serialize(answer))!;
        Assert.Equal(citation.SourceLocation, Assert.Single(Assert.Single(restored.Fields).Citations).SourceLocation);
    }

    [Fact]
    public async Task SamePageNumbersRemainDistinguishableAcrossContainerSources() {
        var source = new OfficeDocumentReadResult { Source = new() { Path = "mail.eml" }, Blocks = [
            new() { Id = "a", Text = "Amount 42", Location = new() { Path = "mail.eml::a.pdf", PageNumber = 1 } },
            new() { Id = "b", Text = "Amount 7", Location = new() { Path = "mail.eml::b.pdf", PageNumber = 1 } }
        ] };
        var document = OfficeAIDocument.FromReadResult([1], source);
        var executor = new Executor("{\"claims\":[{\"text\":\"The amounts differ.\",\"evidence\":[{\"id\":\"e1\",\"quote\":\"42\"},{\"id\":\"e2\",\"quote\":\"7\"}]}],\"fields\":[],\"blocks\":[],\"tables\":[]}");
        var result = await new OfficeAIEngine(executor).RunAsync(document, Request());
        var citations = Assert.Single(result.Claims).Citations;
        Assert.Equal(new[] { "mail.eml::a.pdf", "mail.eml::b.pdf" }, citations.Select(item => item.SourceLocation!.Path));
        Assert.All(citations, item => Assert.Equal(1, item.PageNumber));
        source.Blocks[0].Location.Path = "mail.eml::other.pdf";
        Assert.NotEqual(document.SnapshotHash, OfficeAIDocument.FromReadResult([1], source).SnapshotHash);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ParseCoordinatesRequireACommonSourceContainer(bool sameSource) {
        const string firstPath = "mail.eml::a.pdf";
        var source = new OfficeDocumentReadResult { Blocks = [
            new() { Id = "a", Text = "Amount 42", Location = new() { Path = firstPath, PageNumber = 1 } },
            new() { Id = "b", Text = "Amount 7", Location = new() { Path = sameSource ? firstPath : "mail.eml::b.pdf", PageNumber = 1 } }
        ] };
        var evidence = new[] { new { id = "e1", quote = "42" }, new { id = "e2", quote = "7" } };
        string response = JsonSerializer.Serialize(new {
            claims = Array.Empty<object>(), fields = Array.Empty<object>(),
            blocks = new[] { new { kind = "paragraph", text = "Amounts 42 and 7", evidence } },
            tables = new[] { new { title = "Amounts", columns = new[] { "Amount" }, rows = new[] { new[] { "42" }, new[] { "7" } }, evidence } }
        });
        var document = OfficeAIDocument.FromReadResult([1], source);
        var result = await new OfficeAIEngine(new Executor(response)).RunAsync(document, Request() with { Operation = OfficeAIOperation.Parse });
        Assert.Equal(OfficeAIResultStatus.Completed, result.Status);
        ReaderLocation[] locations = [Assert.Single(result.Blocks).Block.Location,
            Assert.IsType<ReaderLocation>(Assert.Single(result.Tables).Table.Location)];
        Assert.All(locations, location => {
            Assert.Equal(sameSource ? firstPath : null, location.Path);
            Assert.Equal(sameSource ? (int?)1 : null, location.PageNumber);
        });
    }

    [Theory]
    [InlineData("sheet", false)]
    [InlineData("page", false)]
    [InlineData("slide", false)]
    [InlineData("table", false)]
    [InlineData("same", true)]
    public async Task ParseCoordinatesDoNotOutliveTheirContainer(string differingCoordinate, bool sameContainer) {
        ReaderLocation Location(bool second) => new() {
            Path = "source", Sheet = differingCoordinate == "sheet" ? (second ? "B" : "A") : null,
            PageNumber = differingCoordinate == "page" ? (second ? 2 : 1) : null,
            Slide = differingCoordinate == "slide" ? (second ? 2 : 1) : null,
            A1Range = "A2:B3", TableIndex = differingCoordinate == "table" && second ? 1 : 0
        };
        var source = new OfficeDocumentReadResult { Blocks = [
            new() { Id = "a", Text = "Amount 42", Location = Location(false) },
            new() { Id = "b", Text = "Amount 7", Location = Location(true) }
        ] };
        var evidence = new[] { new { id = "e1", quote = "42" }, new { id = "e2", quote = "7" } };
        string response = JsonSerializer.Serialize(new {
            claims = Array.Empty<object>(), fields = Array.Empty<object>(),
            blocks = new[] { new { kind = "paragraph", text = "Amounts 42 and 7", evidence } },
            tables = new[] { new { title = "Amounts", columns = new[] { "Amount" }, rows = new[] { new[] { "42" }, new[] { "7" } }, evidence } }
        });
        var result = await new OfficeAIEngine(new Executor(response)).RunAsync(OfficeAIDocument.FromReadResult([1], source),
            Request() with { Operation = OfficeAIOperation.Parse });

        Assert.Equal(OfficeAIResultStatus.Completed, result.Status);
        ReaderLocation[] locations = [Assert.Single(result.Blocks).Block.Location, Assert.Single(result.Tables).Table.Location!];
        Assert.All(locations, location => {
            Assert.Equal("source", location.Path);
            Assert.Equal(sameContainer ? "A2:B3" : null, location.A1Range);
            Assert.Equal(sameContainer ? (int?)0 : null, location.TableIndex);
        });
        Assert.Equal(new[] { Location(false).Sheet, Location(true).Sheet }, Assert.Single(result.Blocks).Citations.Select(citation => citation.SourceLocation!.Sheet));
        Assert.Equal(new[] { Location(false).TableIndex, Location(true).TableIndex }, Assert.Single(result.Tables).Citations.Select(citation => citation.SourceLocation!.TableIndex));
    }
}
