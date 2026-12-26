using OfficeIMO;
using System.Collections;
using System.Text.Json;
using System.Text.Json.Nodes;
using Apache.Arrow;
using OfficeIMO.Adf;
using OfficeIMO.Csv;
using OfficeIMO.Data;
using OfficeIMO.Data.Arrow;
using OfficeIMO.Data.Conversions;
using OfficeIMO.DocBook;
using OfficeIMO.Excel;
using OfficeIMO.GoogleWorkspace.Auth.GoogleApis;
using OfficeIMO.BrowserData;
using OfficeIMO.Opml;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Printing;
using OfficeIMO.Workflows;

ArchiveScenario.Run();

var adfAttributes = new ReadOnlyObjectDictionary(new Dictionary<string, object?> {
    ["html"] = "<strong>Ready</strong>",
    ["enabled"] = true
});
JsonElement adfValue = new AdfNode("extension")
    .SetAttribute("parameters", adfAttributes)
    .Attributes["parameters"];
if (adfValue.ValueKind != JsonValueKind.Object || !adfValue.GetProperty("enabled").GetBoolean()) {
    throw new InvalidOperationException("The ADF read-only dictionary did not retain its JSON object shape.");
}

OpmlDocument opml = OpmlDocument.Create();
opml.AddOutline("AOT root").AddChild("AOT child");
if (OpmlDocument.Parse(opml.ToOpml()).Outlines.Single().Children.Single().Text != "AOT child") {
    throw new InvalidOperationException("The OPML create/write/reopen path did not survive NativeAOT.");
}

BrowserBookmarks bookmarks = BrowserBookmarks.Create();
bookmarks.Toolbar.AddFolder("AOT folder").AddBookmark("AOT bookmark", "https://example.com/");
foreach (BrowserBookmarkFormat format in new[] { BrowserBookmarkFormat.NetscapeHtml, BrowserBookmarkFormat.ChromiumJson, BrowserBookmarkFormat.FirefoxJsonLz4 }) {
    byte[] saved = bookmarks.ToBytes(new BrowserBookmarksSaveOptions { Format = format });
    if (BrowserBookmarks.Load(new MemoryStream(saved)).GetBookmarks().Single().Title != "AOT bookmark") {
        throw new InvalidOperationException($"The {format} bookmark create/write/reopen path did not survive NativeAOT.");
    }
}

DocBookDocument docBook = DocBookDocument.Create();
docBook.Title = "AOT guide";
docBook.AddSection("Start").AddParagraph("Body");
if (!DocBookDocument.Parse(docBook.ToDocBook()).Validate().IsValid) {
    throw new InvalidOperationException("The DocBook create/write/reopen path did not survive NativeAOT.");
}

string readerJson = OfficeDocumentReadResultJson.ToJson(new OfficeDocumentReadResult {
    Metadata = new[] {
        new OfficeDocumentMetadataEntry {
            Id = "metadata-1",
            Category = "core",
            Name = "fixture",
            Attributes = new Dictionary<string, string> {
                ["zeta"] = "last",
                ["alpha"] = "first"
            }
        }
    }
});
int alphaIndex = readerJson.IndexOf("\"alpha\"", StringComparison.Ordinal);
int zetaIndex = readerJson.IndexOf("\"zeta\"", StringComparison.Ordinal);
if (alphaIndex < 0 || zetaIndex < 0 || alphaIndex > zetaIndex) {
    throw new InvalidOperationException("Reader metadata attributes were not serialized deterministically.");
}

var store = new InMemoryTokenStore();
var adapter = new GoogleApisDataStoreAdapter(store);
await adapter.StoreAsync("officeimo-aot", "token-marker");
var value = await adapter.GetAsync<string>("officeimo-aot");

if (!string.Equals(value, "token-marker", StringComparison.Ordinal)) {
    throw new InvalidOperationException("The Google APIs data-store adapter did not round-trip its value.");
}

using var tabularStream = new System.IO.MemoryStream(System.Text.Encoding.UTF8.GetBytes("Id,Name\n1,Ada\n"));
using var csvReader = CsvDocument.OpenReader(tabularStream,
            options: new CsvLoadOptions { InferSchema = true });
if (!csvReader.Read() || csvReader.GetInt32(0) != 1 || csvReader.GetString(1) != "Ada") {
    throw new InvalidOperationException("The canonical tabular reader did not read its NativeAOT CSV fixture.");
}

using var parallelReader = CsvDocument.OpenReader(new System.IO.StringReader("Id,Name\n1,Ada\n2,Grace\n"));
AotCsvRow[] parallelRows = parallelReader.RowsAsParallel<AotCsvRow>(map => map
    .FromColumn<int>("Id", static (row, id) => { row.Id = id; return row; })
    .FromColumn<string>("Name", static (row, name) => { row.Name = name; return row; }),
    new ParallelRowMappingOptions {
        MaxDegreeOfParallelism = 2,
        BatchSize = 1
    }).ToArray();
if (parallelRows.Length != 2
    || parallelRows[0].Id != 1
    || parallelRows[0].Name != "Ada"
    || parallelRows[1].Id != 2
    || parallelRows[1].Name != "Grace") {
    throw new InvalidOperationException("The explicit ordered-parallel CSV mapping did not survive NativeAOT.");
}

using var generatedReader = CsvDocument.OpenReader(new System.IO.StringReader("Id,Name\n3,Katherine\n"));
AotGeneratedRow generatedRow = generatedReader
    .RowsAs<AotGeneratedRow>(AotGeneratedRowRowMapping.Configure)
    .Single();
if (generatedRow.Id != 3 || generatedRow.Name != "Katherine") {
    throw new InvalidOperationException("The source-generated row mapping did not survive NativeAOT.");
}

using var arrowReader = CsvDocument.OpenReader(new System.IO.StringReader("Id,Name\n4,Dorothy\n"),
            options: new CsvLoadOptions { InferSchema = true });
using RecordBatch arrowBatch = arrowReader
    .ReadArrowBatches(new ArrowReaderOptions { BatchSize = 1 })
    .Single();
if (arrowBatch.Length != 1 || arrowBatch.Schema.FieldsList.Count != 2) {
    throw new InvalidOperationException("The bounded Apache Arrow adapter did not survive NativeAOT.");
}

using var excelSourceStream = new System.IO.MemoryStream();
using (var writer = ExcelDocument.CreateWriter(excelSourceStream, new ExcelWriterOptions {
    IncludeCellReferences = false, SharedStrings = false,
    LeaveOpen = true
})) {
    writer.WriteTable("Data", new[] {
        new AotExcelRow { Id = 1, Name = "Ada" },
        new AotExcelRow { Id = 2, Name = "Grace" }
    }, new[] { "Id", "Name" }, static (rowWriter, row) => rowWriter.Write(row.Id).Write(row.Name));
}
excelSourceStream.Position = 0;
using var excelSourceReader = ExcelDocument.OpenReader(
    excelSourceStream,
    new ExcelReaderOptions {
        SheetName = "Data",
        InferSchema = true
    });
using var excelStream = new System.IO.MemoryStream();
using (var writer = ExcelDocument.CreateWriter(excelStream, new ExcelWriterOptions {
    IncludeCellReferences = false, SharedStrings = false,
    LeaveOpen = true
})) {
    writer.WriteTable("Data", excelSourceReader);
}
excelStream.Position = 0;
using var excelReader = ExcelDocument.OpenReader(
    excelStream,
    new ExcelReaderOptions {
        SheetName = "Data",
        InferSchema = true
    });
AotExcelRow[] excelRows = excelReader.RowsAsParallel(
    static record => new AotExcelRow {
        Id = record.GetInt32(0),
        Name = record.GetString(1)
    },
    new ParallelRowMappingOptions {
        MaxDegreeOfParallelism = 2,
        BatchSize = 1
    }).ToArray();
if (excelRows.Length != 2
    || excelRows[0].Id != 1
    || excelRows[0].Name != "Ada"
    || excelRows[1].Id != 2
    || excelRows[1].Name != "Grace") {
    throw new InvalidOperationException("The IDataReader XLSX write fallback and ordered-parallel Excel mapping did not survive NativeAOT.");
}

JsonNode dataRows = JsonNode.Parse("[{\"id\":1,\"name\":\"Ada\",\"tags\":[\"math\"]},{\"id\":2,\"name\":\"Grace\",\"tags\":[]}]")!;
JsonNode? yamlBack = dataRows.ToYaml().ToJson();
JsonNode? tomlBack = new JsonObject { ["people"] = dataRows.DeepClone() }.ToToml().ToJson();
using var dataWorkbook = new System.IO.MemoryStream();
dataRows.SaveAsExcel(dataWorkbook);
dataWorkbook.Position = 0;
using (ExcelDocument dataDocument = ExcelDocument.Load(dataWorkbook)) {
    JsonNode? sheetBack = dataDocument.Sheets[0].ToJson();
    if (yamlBack?[1]?["name"]?.GetValue<string>() != "Grace"
        || tomlBack?["people"]?[0]?["tags"]?[0]?.GetValue<string>() != "math"
        || sheetBack?[0]?["name"]?.GetValue<string>() != "Ada") {
        throw new InvalidOperationException("The structured-data conversions did not survive NativeAOT.");
    }
}

string workflowRoot = System.IO.Path.Combine(
    System.IO.Path.GetTempPath(),
    "OfficeIMO-AotWorkflow-" + Guid.NewGuid().ToString("N"));
System.IO.Directory.CreateDirectory(workflowRoot);
try {
    string sourcePdf = System.IO.Path.Combine(workflowRoot, "source.pdf");
    PdfDocument.Create(compose => compose
        .Settings(options => options.TaggedStructureMode = PdfTaggedStructureMode.CatalogMarkers)
        .Page(page => page.Content(content => content
            .Element(element => element
                .Semantic(PdfSemanticRole.Article)
                .Padding(global::OfficeIMO.OfficeInsets.Uniform(global::OfficeIMO.OfficeLength.Points(6)))
                .Content(article => article
                    .Paragraph(paragraph => paragraph.AddText("Native workflow source"))
                    .Row(row => row
                        .FixedColumn(global::OfficeIMO.OfficeLength.Points(36), cell => cell.Paragraph("AOT"))
                        .RelativeColumn(cell => cell.Paragraph("layout"))))))))
        .Save(sourcePdf);

    PdfTaggedContentInfo? nativeTags = PdfDocument.Load(sourcePdf).Inspect().TaggedContent;
    if (nativeTags == null || !nativeTags.StructureElements.Any(element => element.StructureType == "Art")) {
        throw new InvalidOperationException("The PDF authoring structure did not survive NativeAOT.");
    }

    PrintPlan printPlan = PrintPlan.Create(PdfDocument.Load(sourcePdf));
    if (printPlan.SourcePageCount != 1 || printPlan.Sheets.Count != 1) {
        throw new InvalidOperationException("The PDF print workflow did not produce one NativeAOT sheet.");
    }

    var workflowRunner = new OfficeWorkflowRunner();
    string imageDirectory = System.IO.Path.Combine(workflowRoot, "pages");
    PdfPageImageExportResult export = await workflowRunner.ExportPdfPagesAsync(new PdfPageImageExportRequest {
        InputPath = sourcePdf,
        OutputDirectory = imageDirectory,
        Format = OfficeIMO.OfficeImageExportFormat.Png
    });
    if (!export.Succeeded || export.Files.Count != 1) {
        throw new InvalidOperationException("The PDF page export workflow did not survive NativeAOT: " + export.Summary);
    }

    string assemblySourcePdf = System.IO.Path.Combine(workflowRoot, "assembly-source.pdf");
    PdfDocument.Create(compose => compose.Content(content => content.Paragraph("Native assembly source")))
        .Save(assemblySourcePdf);
    string assembledPdf = System.IO.Path.Combine(workflowRoot, "assembled.pdf");
    PdfAssemblyResult assembly = await workflowRunner.AssemblePdfAsync(new PdfAssemblyRequest {
        Sources = new[] { assemblySourcePdf, export.Files[0].Path },
        OutputPath = assembledPdf
    });
    if (!assembly.Succeeded || assembly.PageCount != 2) {
        throw new InvalidOperationException("The heterogeneous PDF assembly workflow did not survive NativeAOT: " + assembly.Summary);
    }
    await ConversionBatchScenario.RunAsync(workflowRoot);
} finally {
    if (System.IO.Directory.Exists(workflowRoot)) {
        System.IO.Directory.Delete(workflowRoot, recursive: true);
    }
}

Console.WriteLine("PASS | production libraries fully rooted; Google APIs, tabular, data conversion, and PDF workflow contracts passed from NativeAOT.");

file sealed class AotCsvRow {
    public int Id { get; set; }
    public string Name { get; set; } = string.Empty;
}

file sealed class AotExcelRow {
    public int Id { get; set; }
    public string Name { get; set; } = string.Empty;
}

[GenerateRowMapper]
internal sealed class AotGeneratedRow {
    [DataColumn("Id")]
    public int Id { get; set; }

    public string Name { get; set; } = string.Empty;
}

file sealed class InMemoryTokenStore : IGoogleWorkspaceTokenStore {
    private readonly Dictionary<string, object?> _values = new(StringComparer.Ordinal);

    public Task StoreAsync<T>(string key, T value, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        _values[key] = value;
        return Task.CompletedTask;
    }

    public Task DeleteAsync<T>(string key, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        _values.Remove(key);
        return Task.CompletedTask;
    }

    public Task<T?> GetAsync<T>(string key, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult(_values.TryGetValue(key, out var value) ? (T?)value : default);
    }

    public Task ClearAsync(CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        _values.Clear();
        return Task.CompletedTask;
    }
}

file sealed class ReadOnlyObjectDictionary : IReadOnlyDictionary<string, object?> {
    private readonly IReadOnlyDictionary<string, object?> _values;

    public ReadOnlyObjectDictionary(IReadOnlyDictionary<string, object?> values) {
        _values = values;
    }

    public object? this[string key] => _values[key];
    public IEnumerable<string> Keys => _values.Keys;
    public IEnumerable<object?> Values => _values.Values;
    public int Count => _values.Count;
    public bool ContainsKey(string key) => _values.ContainsKey(key);
    public bool TryGetValue(string key, out object? value) => _values.TryGetValue(key, out value);
    public IEnumerator<KeyValuePair<string, object?>> GetEnumerator() => _values.GetEnumerator();
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
