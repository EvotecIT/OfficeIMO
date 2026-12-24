using System.IO.Compression;
using ModelContextProtocol.Protocol;
using OfficeIMO.Pdf;
using OfficeIMO.Tool.Agent;
using OfficeIMO.Tool.Mcp;
using Xunit;

namespace OfficeIMO.Tool.Tests;

public sealed class McpFailureReasonTests {
    [Theory]
    [InlineData("denied.pdf", "does not allow copying")]
    [InlineData("locked.pdf", "requires a password")]
    [InlineData("damaged.xlsx", "damaged")]
    [InlineData("large.docx", "MaxInputBytes")]
    public async Task ReadingAndConvertingSayWhyAFileIsRefused(string name, string reason) {
        string root = Path.Combine(Path.GetTempPath(), "officeimo-mcp-reason-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try {
            string source = Path.Combine(root, name);
            Create(source);
            var tools = new OfficeImoMcpTools(new OfficeImoAgentService(new AgentPathPolicy([root])));
            var results = new List<CallToolResult> {
                await tools.InspectAsync(source),
                await tools.SearchAsync(source, "budget"),
                await tools.ConvertAsync(source, Path.Combine(root, "out.md"), "markdown")
            };
            // A route conversion has its own, larger input limit.
            if (name != "large.docx") {
                string format = name.EndsWith(".pdf", StringComparison.Ordinal) ? "html" : "pdf";
                results.Add(await tools.ConvertAsync(source, Path.Combine(root, "out." + format), format));
            }
            if (name.EndsWith(".pdf", StringComparison.Ordinal)) {
                results.Add(await tools.ExtractPdfPagesAsync(source, Path.Combine(root, "pages.pdf"), "1"));
                results.Add(await tools.SplitPdfAsync(source, Path.Combine(root, "parts")));
            }
            Assert.All(results, result => {
                Assert.True(result.IsError);
                string text = string.Join(" ", result.Content.OfType<TextContentBlock>().Select(block => block.Text));
                Assert.Contains(reason, text, StringComparison.Ordinal);
                foreach (string hidden in new[] { "PermissionPolicy", "inner exception", root }) Assert.DoesNotContain(hidden, text, StringComparison.Ordinal);
                Assert.DoesNotContain("PermissionPolicy", result.StructuredContent?.GetRawText() ?? "", StringComparison.Ordinal);
            });
            Assert.Equal(source, Assert.Single(Directory.GetFiles(root)));
        } finally { Directory.Delete(root, recursive: true); }
    }

    private static void Create(string path) {
        switch (Path.GetFileName(path)) {
            case "denied.pdf": Pdf(PdfStandardEncryptionOptions.ForPermissions("owner", PdfStandardPermissions.Accessibility)); break;
            case "locked.pdf": Pdf(new PdfStandardEncryptionOptions("reader") { OwnerPassword = "owner" }); break;
            case "large.docx":
                using (FileStream file = File.Create(path)) file.SetLength(OfficeIMO.Tool.Commands.Reader.ReaderToolArguments.DefaultMaxInputBytes + 1);
                break;
            default:
                using (ZipArchive package = ZipFile.Open(path, ZipArchiveMode.Create)) {
                    Part("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>""");
                    Part("_rels/.rels", """<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>""");
                    Part("xl/workbook.xml", "<workbook><sheets>");
                    void Part(string name, string xml) {
                        using var writer = new StreamWriter(package.CreateEntry(name).Open());
                        writer.Write(xml);
                    }
                }
                break;
        }
        void Pdf(PdfStandardEncryptionOptions encryption) => File.WriteAllBytes(path, PdfDocument.Create(
            document => document.Content(content => content.Paragraph(paragraph => paragraph.AddText("Secret budget"))),
            new PdfCreateOptions().Encryption(encryption)).ToBytes());
    }
}
