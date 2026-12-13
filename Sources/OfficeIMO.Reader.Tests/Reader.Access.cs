using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeIMO.Access;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Access;
using OfficeIMO.Reader.All;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderAccessTests {
    [Theory]
    [InlineData(AccessFileFormat.Mdb, "inventory.mdb")]
    [InlineData(AccessFileFormat.Accdb, "inventory.accdb")]
    public void DefaultInventoryDoesNotDiscloseRows(AccessFileFormat format, string path) {
        using var source = Database(format);
        var reader = new OfficeDocumentReaderBuilder().AddAllOfficeIMOHandlers().Build();
        var result = reader.ReadDocument(source, path, new ReaderOptions { ComputeHashes = true });
        Assert.Equal(ReaderInputKind.Access, result.Kind);
        Assert.Contains("officeimo.reader.access", result.CapabilitiesUsed);
        Assert.Contains(result.Chunks, c => c.Location.HeadingPath == "Contacts");
        Assert.All(result.Chunks, chunk => {
            Assert.False(chunk.Tables?.Count > 0);
            Assert.False(string.IsNullOrEmpty(result.Source.SourceHash));
            Assert.Equal(result.Source.SourceHash, chunk.SourceHash);
            Assert.Equal(DocumentReaderEngine.ComputeChunkHash(chunk), chunk.ChunkHash);
        });
        string json = result.ToJson();
        Assert.DoesNotContain("Gdańsk", json);
        Assert.DoesNotContain("Confidential", json);
        var invalid = JsonNode.Parse(json)!.AsObject();
        invalid["schemaVersion"] = 19;
        Assert.Equal(ReaderInputKind.Access, OfficeDocumentReadResultJson.Deserialize(invalid.ToJsonString()).Kind);
        invalid["schemaVersion"] = 18;
        Assert.Throws<JsonException>(() => OfficeDocumentReadResultJson.Deserialize(invalid.ToJsonString()));
    }

    [Fact]
    public void SelectedRowsSurviveTransportWithProvenanceAndOmissions() {
        var selection = new[] { "contacts", "Contacts", "Empty", "Missing" };
        var reader = new OfficeDocumentReaderBuilder().AddAccessHandler(new ReaderAccessOptions { TableNames = selection }).Build();
        selection[0] = "Private";
        using var source = Database(AccessFileFormat.Mdb);
        var result = reader.ReadDocument(source, "wrong.txt", new ReaderOptions {
            DetectionMode = ReaderDetectionMode.PreferContent, MaxTableRows = 1, ComputeHashes = true
        });
        var copy = OfficeDocumentReadResultJson.Deserialize(result.ToJson());
        Assert.Equal(ReaderInputKind.Access, copy.Kind);
        Assert.Equal(3, copy.Chunks.Count);
        Assert.DoesNotContain("Confidential", copy.ToJson());
        Assert.Contains(copy.Diagnostics, d => d.Code == "access.table.unavailable");
        Assert.Contains(copy.Chunks[0].Warnings!, w => w.Contains("Binary"));
        Assert.Equal(new[] { "Gdańsk", "" }, Assert.Single(Assert.Single(copy.Chunks[0].Tables!).Rows));
        Assert.Equal(1, copy.Chunks[1].Location.SourceBlockIndex);
        Assert.Equal("Contacts", copy.Chunks[1].Location.HeadingPath);
        Assert.Equal(copy.Source.SourceHash, copy.Chunks[1].SourceHash);
        Assert.Empty(Assert.Single(copy.Chunks[2].Tables!).Rows);
    }

    [Fact]
    public void ExtractionBudgetsSpanAllSelectedTables() {
        using var source = Database(AccessFileFormat.Accdb);
        var reader = new OfficeDocumentReaderBuilder().AddAccessHandler(new ReaderAccessOptions {
            TableNames = new[] { "Contacts", "Private" }, MaxRows = 2
        }).Build();
        Assert.Throws<ReaderResourceLimitException>(() => reader.ReadDocument(source, "data.accdb"));
        source.Position = 0;
        reader = new OfficeDocumentReaderBuilder().AddAccessHandler(new ReaderAccessOptions {
            ObjectNames = new[] { "Contacts" }, MaxCharacters = 3
        }).Build();
        Assert.Throws<ReaderResourceLimitException>(() => reader.ReadDocument(source, "data.accdb"));
    }

    [Fact]
    public void SingleTableReportsRowBudgetAndCountsUnicodeCharacters() {
        using var db = AccessDocument.Create();
        var table = db.Tables.Add("Notes");
        table.Columns.Add("Memo", AccessDataType.LongText);
        var text = new string('Ł', 3000);
        table.AppendRow(new AccessRowValues { ["Memo"] = text });
        table.AppendRow(new AccessRowValues { ["Memo"] = "Second" });
        using var file = new MemoryStream();
        db.Save(file);
        file.Position = 0;
        var options = new ReaderAccessOptions { TableNames = new[] { "Notes" }, MaxRows = 1, MaxCharacters = 5000 };
        var reader = new OfficeDocumentReaderBuilder().AddAccessHandler(options).Build();
        Assert.Throws<ReaderResourceLimitException>(() => reader.ReadDocument(file, "notes.accdb"));
        options.MaxRows = 2;
        file.Position = 0;
        reader = new OfficeDocumentReaderBuilder().AddAccessHandler(options).Build();
        Assert.Contains(text, reader.ReadDocument(file, "notes.accdb").Chunks[0].Text);
    }

    private static MemoryStream Database(AccessFileFormat format) {
        using var db = AccessDocument.Create(new AccessCreateOptions { Format = format });
        var table = db.Tables.Add("Contacts");
        table.Columns.Add("City", AccessDataType.ShortText);
        table.Columns.Add("Photo", AccessDataType.Binary);
        table.AppendRow(new AccessRowValues { ["City"] = "Gdańsk", ["Photo"] = new byte[] { 1, 2, 3 } });
        table.AppendRow(new AccessRowValues { ["City"] = "Warsaw" });
        var other = db.Tables.Add("Private");
        other.Columns.Add("Name", AccessDataType.ShortText);
        other.AppendRow(new AccessRowValues { ["Name"] = "Confidential" });
        db.Tables.Add("Empty").Columns.Add("Name", AccessDataType.ShortText);
        var source = new MemoryStream();
        db.Save(source);
        source.Position = 0;
        return source;
    }
}
