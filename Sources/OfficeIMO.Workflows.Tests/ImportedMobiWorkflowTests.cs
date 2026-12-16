using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed class ImportedMobiWorkflowTests {
    [Fact]
    public async Task EncryptedPdfUsesRendererCredentialsForOutputValidation() {
        string source = Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.azw3");
        using var directory = new TemporaryOutputDirectory();
        string output = Path.Combine(directory.Path, "encrypted.pdf");
        var html = new HtmlPdfExportOptions();
        html.PdfOptions.Encryption("reader", "owner");

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = "ebook-mobi-pdf",
            InputPath = source,
            OutputPath = output,
            ConversionOptions = new OfficeConversionOptions { HtmlPdf = html }
        });

        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => {
            using PdfDocument locked = PdfDocument.Load(output);
            _ = locked.Inspect();
        }).Reason);
        var readOptions = new PdfLoadOptions { Password = "reader" };
        using PdfDocument reopened = PdfDocument.Load(output, readOptions);
        Assert.True(reopened.Inspect(readOptions).PageCount > 0);
    }

    [Fact]
    public async Task StrictPdfRenderKeepsImportFindingsAndLeavesTheDestinationIntact() {
        string source = Path.Combine(AppContext.BaseDirectory, "Fixtures", "harbour.mobi");
        using var directory = new TemporaryOutputDirectory();
        string output = Path.Combine(directory.Path, "book.pdf");
        await File.WriteAllTextAsync(output, "Existing destination");
        var html = new HtmlPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail };
        html.PdfOptions.ResourcePolicy.AllowEmbeddedPackageResources = false;

        OfficeConversionException error = await Assert.ThrowsAsync<OfficeConversionException>(() =>
            OfficeConverter.ConvertAsync(source, output, new OfficeConversionOptions {
                RouteId = "ebook-mobi-pdf", HtmlPdf = html, FileConflict = OfficeFileConflictPolicy.Replace
            }));

        Assert.Contains(error.Report.Diagnostics, item => item.Code == "MOBI_MARKUP_APPROXIMATED" && item.Location == "mbp:pagebreak");
        Assert.Contains(error.Report.Diagnostics, item => item.Format != "OfficeIMO.Mobi" && item.LossKind != OfficeConversionLossKind.None);
        Assert.Equal("Existing destination", await File.ReadAllTextAsync(output));
    }

    [Theory]
    [InlineData("epub-azw3", ".epub")]
    [InlineData("markdown-azw3", ".md")]
    [InlineData("docx-azw3", ".docx")]
    public async Task PublishesAzw3ThroughTheWorkflowWithStrictSettings(string route, string extension) {
        using var directory = new TemporaryOutputDirectory();
        string source = Path.Combine(directory.Path, "book" + extension);
        string output = Path.Combine(directory.Path, "book.azw3");
        const string text = "The canal is open.";
        if (extension == ".epub") {
            var book = OfficeIMO.Epub.EpubPublication.Create(new OfficeIMO.Epub.EpubPublicationCreateOptions { Title = "Canal" });
            book.AddChapter("one", "EPUB/one.xhtml", "Read first", "<p>" + text + "</p>");
            book.Save(source);
        } else if (extension == ".docx") {
            using var document = WordDocument.Create(source);
            document.AddParagraph(text);
            document.Save();
        } else {
            await File.WriteAllTextAsync(source, "# Read first\n\n" + text);
        }

        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(new OfficeWorkflowRequest {
            Operation = OfficeWorkflowOperation.Convert,
            ConversionRouteId = route,
            InputPath = source,
            OutputPath = output,
            ConversionOptions = new OfficeConversionOptions {
                RouteOptions = new OfficeWorkflowRouteOptions(),
                LossPolicy = OfficeLossPolicy.Fail
            }
        });

        Assert.True(result.Succeeded, result.Summary);
        using var azw3 = File.OpenRead(output);
        OfficeIMO.Epub.EpubPublication reopened = OfficeIMO.Mobi.MobiDocument.Load(azw3,
            new OfficeIMO.Mobi.MobiLoadOptions { SourceName = output }).ToEpub();
        using var epub = new MemoryStream();
        reopened.Save(epub);
        epub.Position = 0;
        var bookRead = OfficeIMO.Epub.EpubDocument.Load(epub);
        Assert.Contains(text, Assert.Single(bookRead.Chapters).Text);
    }

    private sealed class TemporaryOutputDirectory : IDisposable {
        internal string Path { get; } = Directory.CreateTempSubdirectory("officeimo-mobi-route-").FullName;

        public void Dispose() => Directory.Delete(Path, recursive: true);
    }
}
