using OfficeIMO.Reader;
using OfficeIMO.Reader.Visio;
using OfficeIMO.Visio;
using System.Globalization;
using System.Text;
using System.Text.Json;
using Xunit;

namespace OfficeIMO.Tests;

[Collection("ReaderRegistryNonParallel")]
public sealed class ReaderVisioModularTests {
    [Fact]
    public void DocumentReaderVisio_LoadedDocumentUsesTheSameSourceIdAsPathRead() {
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
        VisioDocument created = VisioDocument.Create(path);
        created.AddPage("Source identity");
        created.Save();

        try {
            OfficeDocumentReadResult pathResult = VisioReaderAdapter.ReadDocument(path);
            VisioDocument loaded = VisioDocument.Load(path);
            OfficeDocumentReadResult loadedResult = loaded.ReadDocument();

            Assert.Equal(pathResult.Source.SourceId, loadedResult.Source.SourceId);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void DocumentReaderVisio_AdvertisesDefaultAndMapsExplicitReaderInputLimits() {
        ReaderHandlerCapability capability = Assert.Single(
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.Capabilities,
            item => item.Id == OfficeDocumentReaderBuilderVisioExtensions.HandlerId);

        Assert.Equal(VisioLoadOptions.DefaultMaxInputBytes, capability.DefaultMaxInputBytes);
        Assert.Equal(
            VisioLoadOptions.DefaultMaxInputBytes,
            OfficeIMO.Reader.Tests.ReaderTestReaders.All.GetHandlerDefaultMaxInputBytes("diagram.vsdx"));
        Assert.Null(VisioReaderAdapter.CreateLoadOptions(new ReaderOptions()));

        VisioLoadOptions mapped = Assert.IsType<VisioLoadOptions>(
            VisioReaderAdapter.CreateLoadOptions(new ReaderOptions { MaxInputBytes = 700L * 1024L * 1024L }));

        Assert.Equal(700L * 1024L * 1024L, mapped.MaxInputBytes);
    }

    [Fact]
    public void DocumentReaderVisio_ReadVisio_EmitsPageChunkWithShapeDataTable() {
        using MemoryStream stream = BuildSampleVisio();

        List<ReaderChunk> chunks = VisioReaderAdapter.Read(
            stream,
            sourceName: " topology.vsdx ",
            readerOptions: new ReaderOptions { ComputeHashes = true }).ToList();

        ReaderChunk chunk = Assert.Single(chunks);
        Assert.Equal(ReaderInputKind.Visio, chunk.Kind);
        Assert.Equal("topology.vsdx", chunk.Location.Path);
        Assert.Equal(1, chunk.Location.PageNumber);
        Assert.Contains("Gateway", chunk.Markdown, StringComparison.Ordinal);
        Assert.Contains("Gateway -> Service", chunk.Markdown, StringComparison.Ordinal);
        Assert.False(string.IsNullOrWhiteSpace(chunk.SourceId));
        Assert.False(string.IsNullOrWhiteSpace(chunk.SourceHash));
        Assert.False(string.IsNullOrWhiteSpace(chunk.ChunkHash));
        ReaderTable table = Assert.Single(chunk.Tables!);
        Assert.Equal("visio-shape-data", table.Kind);
        Assert.Contains(table.Rows, row => row[0] == "shape" && row[3] == "Owner" && row[5] == "Platform");
        Assert.Contains(table.Rows, row => row[0] == "connector" && row[3] == "Protocol" && row[5] == "TLS");
    }

    [Fact]
    public void DocumentReaderVisio_ReadVisioDocument_MapsBlocksLinksTablesAndPreviewAssets() {
        using MemoryStream stream = BuildSampleVisio();

        OfficeDocumentReadResult result = VisioReaderAdapter.ReadDocument(
            stream,
            sourceName: "topology.vsdx",
            readerOptions: new ReaderOptions { ComputeHashes = true },
            visioOptions: new ReaderVisioOptions { IncludeSvgPreviewAssets = true });

        Assert.Equal(ReaderInputKind.Visio, result.Kind);
        Assert.Equal("topology.vsdx", result.Source.Path);
        Assert.Equal("Topology", result.Source.Title);
        Assert.Contains("officeimo.reader.visio", result.CapabilitiesUsed);
        Assert.Contains("officeimo.reader.visio.rich-v5", result.CapabilitiesUsed);
        Assert.Contains("officeimo.visio.inspection-snapshot", result.CapabilitiesUsed);
        Assert.Contains("officeimo.visio.topology-visual", result.CapabilitiesUsed);
        Assert.Contains("officeimo.visio.svg-preview", result.CapabilitiesUsed);
        OfficeDocumentPage page = Assert.Single(result.Pages);
        Assert.Equal("Topology", page.Name);
        Assert.Equal(576D, page.Width);
        Assert.Equal(360D, page.Height);
        Assert.Contains(result.Blocks, block => block.Kind == "shape" && block.Text.Contains("Gateway", StringComparison.Ordinal));
        Assert.Contains(result.Blocks, block => block.Kind == "connector" && block.Text.Contains("TLS", StringComparison.Ordinal));
        Assert.Same(Assert.Single(result.Tables), Assert.Single(page.Tables));
        Assert.Contains(result.Links, link => link.Uri == "https://example.test/gateway" && link.Text == "Gateway details");
        Assert.Contains(result.Links, link => link.Uri == "https://example.test/flow" && link.Text == "Flow details");
        OfficeDocumentAsset asset = Assert.Single(result.Assets);
        Assert.Equal("preview-svg", asset.Kind);
        Assert.Equal("image/svg+xml", asset.MediaType);
        Assert.Equal("visio-page-0001-preview-svg.svg", asset.FileName);
        Assert.True(asset.Length > 0);
        Assert.False(string.IsNullOrWhiteSpace(asset.PayloadHash));
        Assert.NotNull(asset.PayloadBytes);
        Assert.Same(asset, Assert.Single(page.Assets));
        ReaderVisual visual = Assert.Single(result.Visuals);
        Assert.Equal("network", visual.Kind);
        Assert.Equal("officeimo-visio-topology", visual.Language);
        Assert.Contains("Gateway", visual.Content, StringComparison.Ordinal);
        Assert.Contains("Service", visual.Content, StringComparison.Ordinal);
        using JsonDocument topology = JsonDocument.Parse(visual.Content);
        Assert.Equal("Gateway -> Service", topology.RootElement.GetProperty("edges")[0].GetProperty("label").GetString());
    }

    [Fact]
    public void DocumentReaderVisio_ReadVisioTables_ReturnsShapeDataTablesOnly() {
        using MemoryStream stream = BuildSampleVisio();

        IReadOnlyList<ReaderTable> tables = VisioReaderAdapter.ReadTables(
            stream,
            sourceName: "tables-only.vsdx");

        ReaderTable table = Assert.Single(tables);
        Assert.Equal("visio-shape-data", table.Kind);
        Assert.Equal("tables-only.vsdx", table.Location?.Path);
        Assert.Equal(1, table.Location?.PageNumber);
        Assert.Contains(table.Rows, row => row[0] == "shape" && row[3] == "Owner" && row[5] == "Platform");
        Assert.Contains(table.Rows, row => row[0] == "connector" && row[3] == "Protocol" && row[5] == "TLS");

        using MemoryStream exportStream = BuildSampleVisio();
        ReaderTableExportBundle export = Assert.Single(VisioReaderAdapter.ReadTableExports(
            exportStream,
            sourceName: "tables-only.vsdx"));
        Assert.Equal("tables-only-page-0001-table-0000", export.Id);
        Assert.Contains("Owner,Platform", export.Csv, StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderVisio_ReadVisio_HonorsMaxCharsForPageChunks() {
        using MemoryStream stream = BuildLargeTextVisio();

        List<ReaderChunk> chunks = VisioReaderAdapter.Read(
            stream,
            sourceName: "large.vsdx",
            readerOptions: new ReaderOptions { MaxChars = 256 }).ToList();

        Assert.True(chunks.Count > 1);
        Assert.All(chunks, chunk => {
            Assert.True((chunk.Markdown ?? string.Empty).Length <= 256);
            Assert.True((chunk.Text ?? string.Empty).Length <= 256);
        });
        Assert.Equal(chunks.Count, chunks.Select(chunk => chunk.Id).Distinct(StringComparer.Ordinal).Count());
    }

    [Fact]
    public void DocumentReaderVisio_ReadVisioTables_RespectsMaxTableRows() {
        using MemoryStream stream = BuildManyShapeDataRowsVisio();

        IReadOnlyList<ReaderTable> tables = VisioReaderAdapter.ReadTables(
            stream,
            sourceName: "shape-data.vsdx",
            readerOptions: new ReaderOptions { MaxTableRows = 2 });

        ReaderTable table = Assert.Single(tables);
        Assert.Equal(2, table.Rows.Count);
        Assert.Equal(5, table.TotalRowCount);
        Assert.True(table.Truncated);
        Assert.DoesNotContain(table.Rows, row => row[3] == "Key5");
    }

    [Fact]
    public void DocumentReaderVisio_LoadedDocumentNormalizesReaderOptions() {
        using MemoryStream stream = BuildManyShapeDataRowsVisio();
        VisioDocument document = VisioDocument.Load(stream);

        OfficeDocumentReadResult result = document.ReadDocument(
            options: new ReaderOptions {
                MaxChars = 0,
                MaxTableRows = -1
            });

        ReaderTable table = Assert.Single(result.Tables);
        Assert.Single(table.Rows);
        Assert.True(table.Truncated);
        Assert.NotNull(result.Chunks);
        Assert.Contains(result.Chunks!, chunk =>
            (chunk.Text?.Length ?? 0) > 1
            || (chunk.Markdown?.Length ?? 0) > 1);
        Assert.All(result.Chunks!, chunk => {
            Assert.True((chunk.Text ?? string.Empty).Length <= 256);
            Assert.True((chunk.Markdown ?? string.Empty).Length <= 256);
        });
    }

    [Fact]
    public void DocumentReaderVisio_ReadVisioDocumentJson_EmitsStableTransportShape() {
        using MemoryStream stream = BuildSampleVisio();

        string json = VisioReaderAdapter.ReadDocument(
            stream,
            sourceName: "topology.vsdx",
            visioOptions: new ReaderVisioOptions { IncludeSvgPreviewAssets = true }).ToJson();

        using JsonDocument document = JsonDocument.Parse(json);
        JsonElement root = document.RootElement;
        Assert.Equal(OfficeDocumentReadResultSchema.Id, root.GetProperty("schemaId").GetString());
        Assert.Equal(OfficeDocumentReadResultSchema.CurrentVersion, root.GetProperty("schemaVersion").GetInt32());
        Assert.Equal("Visio", root.GetProperty("kind").GetString());
        Assert.Equal("Topology", root.GetProperty("source").GetProperty("title").GetString());
        Assert.Equal(1, root.GetProperty("pages").GetArrayLength());
        Assert.True(root.GetProperty("blocks").GetArrayLength() >= 3);
        Assert.Equal("preview-svg", root.GetProperty("assets")[0].GetProperty("kind").GetString());
        Assert.Equal("visio-page-0001-preview-svg.svg", root.GetProperty("assets")[0].GetProperty("fileName").GetString());
        Assert.Contains("Gateway", root.GetProperty("markdown").GetString(), StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderVisio_ReadVisioDocument_AlignsLinksAndAssetsWithSnapshotPageOrder() {
        using MemoryStream stream = BuildOutOfOrderVisioPages();

        OfficeDocumentReadResult result = VisioReaderAdapter.ReadDocument(
            stream,
            sourceName: "out-of-order.vsdx",
            visioOptions: new ReaderVisioOptions { IncludeSvgPreviewAssets = true });

        Assert.Equal(new[] { "Earlier", "Later" }, result.Pages.Select(page => page.Name).ToArray());

        OfficeDocumentLink earlierLink = Assert.Single(result.Links, link => link.Text == "Earlier details");
        OfficeDocumentLink laterLink = Assert.Single(result.Links, link => link.Text == "Later details");
        Assert.Equal(1, earlierLink.Location.PageNumber);
        Assert.Equal(2, laterLink.Location.PageNumber);

        OfficeDocumentAsset earlierAsset = Assert.Single(result.Pages[0].Assets);
        OfficeDocumentAsset laterAsset = Assert.Single(result.Pages[1].Assets);
        Assert.Equal("visio-page-0001-preview-svg", earlierAsset.Id);
        Assert.Equal("visio-page-0002-preview-svg", laterAsset.Id);
        Assert.Contains("Earlier Shape", Encoding.UTF8.GetString(earlierAsset.PayloadBytes!), StringComparison.Ordinal);
        Assert.Contains("Later Shape", Encoding.UTF8.GetString(laterAsset.PayloadBytes!), StringComparison.Ordinal);
    }

    [Fact]
    public void DocumentReaderVisio_BuilderHandler_DispatchesVisioStream() {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder()
            .AddVisioHandler(new ReaderVisioOptions { IncludeSvgPreviewAssets = true })
            .Build();
        using MemoryStream stream = BuildSampleVisio();

        List<ReaderChunk> chunks = reader.Enumerate(stream, "registered.vsdx").ToList();

        ReaderChunk chunk = Assert.Single(chunks);
        Assert.Equal(ReaderInputKind.Visio, chunk.Kind);
        Assert.Contains("Gateway", chunk.Markdown, StringComparison.Ordinal);

        stream.Position = 0;
        OfficeDocumentReadResult result = reader.ReadDocument(stream, "registered.vsdx");
        Assert.Contains("officeimo.visio.inspection-snapshot", result.CapabilitiesUsed);
        Assert.NotEmpty(result.Links);
        Assert.Equal("preview-svg", Assert.Single(result.Assets).Kind);

        ReaderHandlerCapability capability = Assert.Single(
            reader.Capabilities,
            item => item.Id == OfficeDocumentReaderBuilderVisioExtensions.HandlerId);
        Assert.True(capability.SupportsDocumentPath);
        Assert.True(capability.SupportsDocumentStream);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void VisioReaderEnforcesExplicitPackageExpansionLimits(bool perPart) {
        OfficeDocumentReader reader = new OfficeDocumentReaderBuilder().AddVisioHandler().Build();
        using MemoryStream stream = BuildSampleVisio();
        var options = new ReaderOptions {
            OpenXmlMaxPartUncompressedBytes = perPart ? 1 : null,
            OpenXmlMaxTotalUncompressedBytes = perPart ? null : 1
        };

        OfficeLimitExceededException error = Assert.Throws<OfficeLimitExceededException>(() =>
            reader.ReadDocument(stream, "topology.vsdx", options));

        Assert.Equal(perPart ? nameof(ReaderOptions.OpenXmlMaxPartUncompressedBytes) : nameof(ReaderOptions.OpenXmlMaxTotalUncompressedBytes),
            error.LimitName);
        Assert.Equal(1, error.Limit);
        var native = Assert.IsType<OfficeLimitExceededException>(error.InnerException);
        Assert.Equal(perPart ? nameof(OfficePackageSecurityOptions.MaxPartUncompressedBytes) : nameof(OfficePackageSecurityOptions.MaxTotalUncompressedBytes), native.LimitName);
    }

    private static MemoryStream BuildSampleVisio() {
        var stream = new MemoryStream();
        VisioDocument document = VisioDocument.Create(stream);
        document.Properties.Title = "Topology";
        document.Properties.Author = "OfficeIMO";
        VisioPage page = document.AddPage("Topology", OfficeLength.Inches(8), OfficeLength.Inches(5));
        VisioShape gateway = page.AddRectangle(OfficeLength.Inches(1.5), OfficeLength.Inches(3.5), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Gateway");
        gateway.SetShapeData("Owner", "Platform", "Owner", VisioShapeDataType.String);
        gateway.AddHyperlink("https://example.test/gateway", "Gateway details");
        VisioShape service = page.AddRectangle(OfficeLength.Inches(5.5), OfficeLength.Inches(3.5), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Service");
        service.SetShapeData("Tier", "Backend", "Tier", VisioShapeDataType.String);
        VisioConnector connector = page.AddConnector(gateway, service, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left });
        connector.Label = "Gateway -> Service";
        connector.SetShapeData("Protocol", "TLS", "Protocol", VisioShapeDataType.String);
        connector.AddHyperlink("https://example.test/flow", "Flow details");
        document.Save();
        stream.Position = 0;
        return stream;
    }

    private static MemoryStream BuildLargeTextVisio() {
        var stream = new MemoryStream();
        VisioDocument document = VisioDocument.Create(stream);
        VisioPage page = document.AddPage("Large", OfficeLength.Inches(8), OfficeLength.Inches(5));
        for (int i = 0; i < 32; i++) {
            page.AddRectangle(OfficeLength.Inches(1 + (i % 4)), OfficeLength.Inches(1 + (i / 4) * 0.3), OfficeLength.Inches(0.8), OfficeLength.Inches(0.2), "Node " + i.ToString("D2", CultureInfo.InvariantCulture) + " " + new string('A', 32));
        }

        document.Save();
        stream.Position = 0;
        return stream;
    }

    private static MemoryStream BuildManyShapeDataRowsVisio() {
        var stream = new MemoryStream();
        VisioDocument document = VisioDocument.Create(stream);
        VisioPage page = document.AddPage("Shape Data", OfficeLength.Inches(8), OfficeLength.Inches(5));
        VisioShape shape = page.AddRectangle(OfficeLength.Inches(1.5), OfficeLength.Inches(3.5), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Data Shape");
        for (int i = 1; i <= 5; i++) {
            string key = "Key" + i.ToString(CultureInfo.InvariantCulture);
            shape.SetShapeData(key, "Value " + i.ToString(CultureInfo.InvariantCulture), key, VisioShapeDataType.String);
        }

        document.Save();
        stream.Position = 0;
        return stream;
    }

    private static MemoryStream BuildOutOfOrderVisioPages() {
        var stream = new MemoryStream();
        VisioDocument document = VisioDocument.Create(stream);

        VisioPage later = document.AddPage("Later", id: 10);
        VisioShape laterShape = later.AddRectangle(OfficeLength.Inches(1.5), OfficeLength.Inches(3.5), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Later Shape");
        laterShape.AddHyperlink("https://example.test/later", "Later details");

        VisioPage earlier = document.AddPage("Earlier", id: 5);
        VisioShape earlierShape = earlier.AddRectangle(OfficeLength.Inches(1.5), OfficeLength.Inches(3.5), OfficeLength.Inches(1.4), OfficeLength.Inches(0.7), "Earlier Shape");
        earlierShape.AddHyperlink("https://example.test/earlier", "Earlier details");

        document.Save();
        stream.Position = 0;
        return stream;
    }
}
