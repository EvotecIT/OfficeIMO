using System.Text.Json;
using ModelContextProtocol.Protocol;
using OfficeIMO.Access;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Tool.Mcp;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class McpOutputSchemaTests {
    [Fact]
    public async Task EveryToolReturnsWhatItsPublishedOutputSchemaPromises() {
        string root = Directory.CreateTempSubdirectory("officeimo-mcp-schema-").FullName;
        try {
            string File(string name) => Path.Combine(root, name);
            string docx = File("report.docx"), pdf = File("source.pdf"), scan = File("scan.pdf"), attached = File("attached.pdf");
            string accdb = File("inventory.accdb"), message = File("message.eml"), bindings = File("sales.json");
            using (var document = WordDocument.Create(docx)) {
                document.Properties.Author = "Author";
                document.AddParagraph("Quarterly report").AddComment("Check this", "Reviewer", "RV");
                document.AddParagraph().AddText("Needs an image description");
                document.Save();
            }
            PdfAutomationCommandTests.CreatePdf(pdf, 3);
            string revised = File("revised.pdf");
            PdfAutomationCommandTests.CreatePdf(revised, 2);
            PdfDocument.Create(d => d.Page(p => p.Size(OfficeLength.Points(200), OfficeLength.Points(100)).Margin(OfficeLength.Points(10)))).Save(scan);
            await System.IO.File.WriteAllBytesAsync(attached, PdfAutomationCommandTests.PdfWithAttachment());
            await System.IO.File.WriteAllTextAsync(message, "Subject: hello\r\nFrom: a@example.com\r\nContent-Type: text/html; charset=utf-8\r\n\r\n<p>body needle</p><script>x</script>");
            await System.IO.File.WriteAllTextAsync(bindings, """{"datasets":{"Sales":[{"Region":"East","Amount":42}]}}""");
            await System.IO.File.WriteAllTextAsync(File("data.yaml"), "# note\nname: one\n");
            using (var document = AccessDocument.Create()) {
                var table = document.Tables.Add("Items");
                table.Columns.Add("Id", AccessDataType.Int32);
                table.Columns.Add("City", AccessDataType.ShortText, 50);
                table.Indexes.AddPrimaryKey("PK_Items", "Id");
                table.AppendRow(new AccessRowValues { ["Id"] = 1, ["City"] = "Warsaw" });
                document.Save(accdb);
            }
            string report = Path.Combine(AppContext.BaseDirectory, "Fixtures", "RegionalSales.rdlc");
            string notes = Path.Combine(AppContext.BaseDirectory, "Fixtures", "OneNote", "testOneNoteEmbeddedWordDoc.one");
            string locked = File("locked.pdf");
            const string PasswordVariable = "OFFICEIMO_SCHEMA_TEST_PDF_PASSWORD";
            Environment.SetEnvironmentVariable(PasswordVariable, "synthetic-owner");
            string certificate = File("signer.pfx"), damaged = File("damaged.pdf");
            PdfEditCommandTests.WriteCertificate(certificate, "synthetic-owner");
            await System.IO.File.WriteAllBytesAsync(damaged, PdfEditCommandTests.DamagedPdf());
            await System.IO.File.WriteAllBytesAsync(locked, PdfDocument.Load(System.IO.File.ReadAllBytes(pdf)).Security
                .Encrypt(new("synthetic-reader") { OwnerPassword = "synthetic-owner" }).Pdf);
            var service = new OfficeImoAgentService(new AgentPathPolicy([root, AppContext.BaseDirectory]),
                pdfOcrCatalog: new OcrEngineCatalog().Register(new WordProvider()), pdfPasswordEnvironmentVariables: [PasswordVariable]);
            var tools = new OfficeImoMcpTools(service);
            string hit = (await service.SearchAsync(docx, "Quarterly")).Results[0].Id;
            string sourceId = (await service.InspectAsync(docx)).SourceId;

            var outputs = new List<(string Tool, CallToolResult Result)> {
                ("officeimo_inspect", await tools.InspectAsync(docx)),
                ("officeimo_inspect_email", await tools.InspectEmailAsync(message)),
                ("officeimo_search", await tools.SearchAsync(docx, "Quarterly")),
                ("officeimo_search_email", await tools.SearchEmailAsync(root, "needle")),
                ("officeimo_fetch", await tools.FetchAsync(sourceId, hit)),
                ("officeimo_list_capabilities", tools.Capabilities(".docx", "convert")),
                ("officeimo_convert", await tools.ConvertAsync(docx, File("report.pdf"))),
                ("officeimo_convert", await tools.ConvertAsync(docx, File("report.md"))),
                ("officeimo_convert", await tools.ConvertAsync(File("data.yaml"), File("data.json"))),
                ("officeimo_edit_access", await tools.EditAccessAsync(accdb, File("copy.accdb"),
                    """[{"table":"Items","operation":"update","key":1,"values":{"City":"Gdynia"}}]""")),
                ("officeimo_export_access", await tools.ExportAccessAsync(accdb, "Items", File("items.csv"))),
                ("officeimo_check_accessibility", await tools.CheckAccessibilityAsync(docx, includeSarif: true)),
                ("officeimo_inspect_hidden_data", await tools.InspectHiddenDataAsync(docx)),
                ("officeimo_remove_hidden_data", await tools.RemoveHiddenDataAsync(docx, File("clean.docx"))),
                ("officeimo_extract_onenote_files", await tools.ExtractOneNoteFilesAsync(notes, File("onenote"))),
                ("officeimo_inspect_report", await tools.InspectReportAsync(report)),
                ("officeimo_export_report", await tools.ExportReportAsync(report, File("sales.pdf"), bindings)),
                ("officeimo_extract_pdf_pages", await tools.ExtractPdfPagesAsync(pdf, File("extracted.pdf"), "last,1")),
                ("officeimo_decrypt_pdf", await tools.DecryptPdfAsync(locked, File("decrypted.pdf"), PasswordVariable)),
                ("officeimo_optimize_pdf", await tools.OptimizePdfAsync(pdf, File("optimized.pdf"))),
                ("officeimo_sanitize_pdf", await tools.SanitizePdfAsync(pdf, File("sanitized.pdf"))),
                ("officeimo_add_pdf_page_numbers", await tools.AddPdfPageNumbersAsync(pdf, File("numbered.pdf"))),
                ("officeimo_add_pdf_watermark", await tools.AddPdfWatermarkAsync(pdf, File("marked.pdf"), "DRAFT")),
                ("officeimo_crop_pdf", await tools.CropPdfAsync(pdf, File("cropped.pdf"), margin: 5)),
                ("officeimo_protect_pdf", await tools.ProtectPdfAsync(pdf, File("protected.pdf"), PasswordVariable)),
                ("officeimo_sign_pdf", await tools.SignPdfAsync(pdf, File("signed.pdf"), certificate, PasswordVariable)),
                ("officeimo_repair_pdf", await tools.RepairPdfAsync(damaged, File("repaired.pdf"))),
                ("officeimo_plan_pdf_repair", await tools.PlanPdfRepairAsync(damaged)),
                ("officeimo_flatten_pdf", await tools.FlattenPdfAsync(pdf, File("flattened.pdf"), acknowledgeRasterOutput: true, pages: "1", dpi: 72)),
                ("officeimo_export_images", await tools.ExportImagesAsync(pdf, File("images"), pages: "1", scale: 0.5)),
                ("officeimo_assemble_pdf", await tools.AssemblePdfAsync([pdf, scan], File("assembled.pdf"))),
                ("officeimo_compare_pdf", await tools.ComparePdfAsync(pdf, revised, File("compared.html"))),
                ("officeimo_convert_pdf_to_pdfa", await tools.ConvertToPdfAAsync(attached, File("archive.pdf"))),
                ("officeimo_export_pdf_pages", await tools.ExportPdfPagesAsync(pdf, File("pages"), pages: "1", dpi: 72)),
                ("officeimo_extract_pdf_assets", await tools.ExtractPdfAssetsAsync(pdf, File("assets"))),
                ("officeimo_ocr_pdf", await tools.SearchablePdfAsync(scan, File("searchable.pdf"), "words", dpi: 72)),
                ("officeimo_list_pdf_ocr_providers", tools.PdfOcrProviders()),
                ("officeimo_plan_pdf_print", await tools.PdfPrintPlanAsync(pdf)),
                ("officeimo_redline_pdf", await tools.RedlinePdfAsync(pdf, revised, File("redline.pdf"))),
                ("officeimo_split_pdf", await tools.SplitPdfAsync(pdf, File("parts")))
            };

            Dictionary<string, JsonElement> schemas = PublishedSchemas(tools);
            Assert.Equal(schemas.Keys.OrderBy(name => name), outputs.Select(output => output.Tool).Distinct().OrderBy(name => name));
            var problems = new List<string>();
            foreach ((string tool, CallToolResult result) in outputs) {
                if (result.IsError == true) problems.Add(tool + ": " + string.Join(" | ", result.Content.OfType<TextContentBlock>().Select(item => item.Text)));
                else Check(schemas[tool], schemas[tool], result.StructuredContent!.Value, tool, problems);
            }
            Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    private static Dictionary<string, JsonElement> PublishedSchemas(OfficeImoMcpTools tools) => McpToolRegistration.Create(tools)
        .Select(tool => tool.ProtocolTool).Where(tool => tool.Name != "officeimo_view_page") // Its answer is a picture.
        .ToDictionary(tool => tool.Name, tool => tool.OutputSchema!.Value);

    // The JSON Schema keywords the published output schemas use.
    private static void Check(JsonElement root, JsonElement schema, JsonElement value, string path, List<string> problems) {
        if (schema.ValueKind != JsonValueKind.Object) return;
        if (schema.TryGetProperty("$ref", out JsonElement reference)) {
            JsonElement target = root;
            foreach (string part in reference.GetString()!.Split('/').Skip(1)) {
                string name = part.Replace("~1", "/").Replace("~0", "~");
                target = target.ValueKind == JsonValueKind.Array ? target[int.Parse(name, System.Globalization.CultureInfo.InvariantCulture)] : target.GetProperty(name);
            }
            Check(root, target, value, path, problems);
        }
        if (schema.TryGetProperty("type", out JsonElement type)) {
            string[] types = type.ValueKind == JsonValueKind.Array ? type.EnumerateArray().Select(item => item.GetString()!).ToArray() : [type.GetString()!];
            if (!types.Any(item => Is(value, item))) {
                problems.Add(path + ": expected " + string.Join(" or ", types) + " but found " + value.GetRawText());
                return;
            }
        }
        if (schema.TryGetProperty("enum", out JsonElement names) && !names.EnumerateArray().Any(item => item.GetRawText() == value.GetRawText()))
            problems.Add(path + ": " + value.GetRawText() + " is not one of " + names.GetRawText());
        if (value.ValueKind == JsonValueKind.Object) {
            if (schema.TryGetProperty("required", out JsonElement required))
                foreach (JsonElement name in required.EnumerateArray())
                    if (!value.TryGetProperty(name.GetString()!, out _)) problems.Add(path + ": missing " + name.GetString());
            schema.TryGetProperty("properties", out JsonElement properties);
            schema.TryGetProperty("additionalProperties", out JsonElement additional);
            foreach (JsonProperty property in value.EnumerateObject()) {
                if (properties.ValueKind == JsonValueKind.Object && properties.TryGetProperty(property.Name, out JsonElement child))
                    Check(root, child, property.Value, path + "." + property.Name, problems);
                else if (additional.ValueKind == JsonValueKind.Object) Check(root, additional, property.Value, path + "." + property.Name, problems);
                else if (properties.ValueKind == JsonValueKind.Object) problems.Add(path + ": undeclared property " + property.Name);
            }
        }
        if (value.ValueKind == JsonValueKind.Array && schema.TryGetProperty("items", out JsonElement items)) {
            int index = 0;
            foreach (JsonElement item in value.EnumerateArray()) Check(root, items, item, path + "[" + index++ + "]", problems);
        }
        if (schema.TryGetProperty("anyOf", out JsonElement choices) && choices.EnumerateArray().All(choice => {
            var attempt = new List<string>();
            Check(root, choice, value, path, attempt);
            return attempt.Count > 0;
        })) problems.Add(path + ": matches no declared alternative");
    }

    private static bool Is(JsonElement value, string type) => type switch {
        "object" => value.ValueKind == JsonValueKind.Object,
        "array" => value.ValueKind == JsonValueKind.Array,
        "string" => value.ValueKind == JsonValueKind.String,
        "boolean" => value.ValueKind is JsonValueKind.True or JsonValueKind.False,
        "null" => value.ValueKind == JsonValueKind.Null,
        "integer" => value.ValueKind == JsonValueKind.Number && value.TryGetInt64(out _),
        "number" => value.ValueKind == JsonValueKind.Number,
        _ => false
    };

    private sealed class WordProvider : IOcrEngineProvider {
        public string Id => "words";
        public string DisplayName => "Words";
        public OcrEngineCapabilities Capabilities => new() { SupportsWordSpans = true };
        public IOcrEngine Create(IReadOnlyDictionary<string, string> options) => new DelegateOcrEngine(Id, (_, _) => Task.FromResult(new OcrResult {
            Provider = Id, Spans = [new OcrTextSpan { Text = "Recognized", Level = OcrTextSpanLevel.Word, Confidence = 1,
                CoordinateUnit = OcrCoordinateUnit.Points, Region = new() { X = 10, Y = 20, Width = 100, Height = 12 } }]
        }), Capabilities);
    }
}
