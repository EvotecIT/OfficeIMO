using System.Text;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfMetadataEditorTests {
    [Fact]
    public void UpdateMetadata_PreservesUnspecifiedFieldsAndPages() {
        byte[] source = BuildTwoPagePdf();

        byte[] edited = PdfMetadataEditor.UpdateMetadata(
            source,
            title: "Updated title",
            keywords: "updated,metadata");

        using var pdf = PdfPigDocument.Open(new MemoryStream(edited));
        Assert.Equal(2, pdf.NumberOfPages);

        PdfDocumentInfo info = PdfInspector.Inspect(edited);
        Assert.Equal(2, info.PageCount);
        Assert.Equal("Updated title", info.Properties.Title);
        Assert.Equal("Original author", info.Properties.Author);
        Assert.Equal("Original subject", info.Properties.Subject);
        Assert.Equal("updated,metadata", info.Properties.Keywords);
        Assert.Equal(595.276, info.Pages[0].Width, 3);
        Assert.Equal(841.89, info.Pages[0].Height, 2);
        Assert.Equal(300, info.Pages[1].Width);
        Assert.Equal(500, info.Pages[1].Height);

        string text = NormalizeExtractedText(PdfReadDocument.Open(edited).ExtractText());
        Assert.Contains("Firstpage", text);
        Assert.Contains("Secondpage", text);
    }

    [Fact]
    public void UpdateMetadata_EmptyStringClearsField() {
        byte[] source = BuildTwoPagePdf();

        byte[] edited = PdfMetadataEditor.UpdateMetadata(source, author: string.Empty);

        PdfDocumentInfo info = PdfInspector.Inspect(edited);
        Assert.Equal("Original title", info.Properties.Title);
        Assert.Null(info.Properties.Author);
        Assert.Equal("Original subject", info.Properties.Subject);
    }

    [Fact]
    public void UpdateMetadata_ReadsFromCurrentStreamPosition() {
        using var stream = CreatePrefixedStream(BuildTwoPagePdf());

        byte[] edited = PdfMetadataEditor.UpdateMetadata(
            stream,
            title: "Stream title",
            keywords: "stream,metadata");

        PdfDocumentInfo info = PdfInspector.Inspect(edited);
        Assert.Equal("Stream title", info.Properties.Title);
        Assert.Equal("Original author", info.Properties.Author);
        Assert.Equal("Original subject", info.Properties.Subject);
        Assert.Equal("stream,metadata", info.Properties.Keywords);
        Assert.Equal(2, info.PageCount);
    }

    [Fact]
    public void UpdateMetadata_WritesToOutputStreamAtCurrentPosition() {
        byte[] source = BuildTwoPagePdf();
        byte[] prefix = Encoding.ASCII.GetBytes("prefix");
        using var output = new MemoryStream();
        output.Write(prefix, 0, prefix.Length);

        PdfMetadataEditor.UpdateMetadata(source, output, title: "Output title");

        byte[] edited = output.ToArray().Skip(prefix.Length).ToArray();
        Assert.Equal(prefix, output.ToArray().Take(prefix.Length).ToArray());

        PdfDocumentInfo info = PdfInspector.Inspect(edited);
        Assert.Equal("Output title", info.Properties.Title);
        Assert.Equal("Original author", info.Properties.Author);
        Assert.Equal(2, info.PageCount);
    }

    [Fact]
    public void UpdateMetadata_WritesStreamInputToOutputStream() {
        using var input = CreatePrefixedStream(BuildTwoPagePdf());
        using var output = new MemoryStream();

        PdfMetadataEditor.UpdateMetadata(input, output, author: "Stream output author");

        PdfDocumentInfo info = PdfInspector.Inspect(output.ToArray());
        Assert.Equal("Original title", info.Properties.Title);
        Assert.Equal("Stream output author", info.Properties.Author);
        Assert.Equal(2, info.PageCount);
    }

    [Fact]
    public void ReplaceMetadata_ReplacesAllFields() {
        byte[] source = BuildTwoPagePdf();

        byte[] edited = PdfMetadataEditor.ReplaceMetadata(source, new PdfDocumentProperties {
            Title = "Replacement title",
            Author = "Replacement author"
        });

        PdfDocumentInfo info = PdfInspector.Inspect(edited);
        Assert.Equal("Replacement title", info.Properties.Title);
        Assert.Equal("Replacement author", info.Properties.Author);
        Assert.Null(info.Properties.Subject);
        Assert.Null(info.Properties.Keywords);
    }

    [Fact]
    public void ReplaceMetadata_ReadsFromCurrentStreamPosition() {
        using var stream = CreatePrefixedStream(BuildTwoPagePdf());

        byte[] edited = PdfMetadataEditor.ReplaceMetadata(stream, new PdfDocumentProperties {
            Title = "Stream replacement",
            Subject = "Stream subject"
        });

        PdfDocumentInfo info = PdfInspector.Inspect(edited);
        Assert.Equal("Stream replacement", info.Properties.Title);
        Assert.Null(info.Properties.Author);
        Assert.Equal("Stream subject", info.Properties.Subject);
        Assert.Null(info.Properties.Keywords);
        Assert.Equal(2, info.PageCount);

        string text = NormalizeExtractedText(PdfReadDocument.Open(edited).ExtractText());
        Assert.Contains("Firstpage", text);
        Assert.Contains("Secondpage", text);
    }

    [Fact]
    public void ReplaceMetadata_WritesToOutputStreamAtCurrentPosition() {
        byte[] source = BuildTwoPagePdf();
        byte[] prefix = Encoding.ASCII.GetBytes("prefix");
        using var output = new MemoryStream();
        output.Write(prefix, 0, prefix.Length);

        PdfMetadataEditor.ReplaceMetadata(source, output, new PdfDocumentProperties {
            Title = "Output replacement",
            Keywords = "output,metadata"
        });

        byte[] edited = output.ToArray().Skip(prefix.Length).ToArray();
        Assert.Equal(prefix, output.ToArray().Take(prefix.Length).ToArray());

        PdfDocumentInfo info = PdfInspector.Inspect(edited);
        Assert.Equal("Output replacement", info.Properties.Title);
        Assert.Null(info.Properties.Author);
        Assert.Null(info.Properties.Subject);
        Assert.Equal("output,metadata", info.Properties.Keywords);
    }

    [Fact]
    public void ReplaceMetadata_WritesStreamInputToOutputStream() {
        using var input = CreatePrefixedStream(BuildTwoPagePdf());
        using var output = new MemoryStream();

        PdfMetadataEditor.ReplaceMetadata(input, output, new PdfDocumentProperties {
            Author = "Output stream author",
            Subject = "Output stream subject"
        });

        PdfDocumentInfo info = PdfInspector.Inspect(output.ToArray());
        Assert.Null(info.Properties.Title);
        Assert.Equal("Output stream author", info.Properties.Author);
        Assert.Equal("Output stream subject", info.Properties.Subject);
        Assert.Null(info.Properties.Keywords);
    }

    [Fact]
    public void UpdateMetadata_WritesPathOutput() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-metadata-" + Guid.NewGuid().ToString("N"));
        string inputPath = Path.Combine(directory, "input.pdf");
        string outputPath = Path.Combine(directory, "out", "metadata.pdf");

        try {
            Directory.CreateDirectory(directory);
            File.WriteAllBytes(inputPath, BuildTwoPagePdf());

            PdfMetadataEditor.UpdateMetadata(inputPath, outputPath, title: "Path title");

            Assert.True(File.Exists(outputPath));
            PdfDocumentInfo info = PdfInspector.Inspect(outputPath);
            Assert.Equal("Path title", info.Properties.Title);
            Assert.Equal("Original author", info.Properties.Author);
            Assert.Equal(2, info.PageCount);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public void ReplaceMetadata_WritesPathOutput() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-metadata-replace-" + Guid.NewGuid().ToString("N"));
        string inputPath = Path.Combine(directory, "input.pdf");
        string outputPath = Path.Combine(directory, "out", "metadata.pdf");

        try {
            Directory.CreateDirectory(directory);
            File.WriteAllBytes(inputPath, BuildTwoPagePdf());

            PdfMetadataEditor.ReplaceMetadata(inputPath, outputPath, new PdfDocumentProperties {
                Title = "Path replacement",
                Author = "Path author"
            });

            Assert.True(File.Exists(outputPath));
            PdfDocumentInfo info = PdfInspector.Inspect(outputPath);
            Assert.Equal("Path replacement", info.Properties.Title);
            Assert.Equal("Path author", info.Properties.Author);
            Assert.Null(info.Properties.Subject);
            Assert.Equal(2, info.PageCount);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public void MetadataPathInputs_ReturnBytesForWrapperPipelines() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-metadata-path-bytes-" + Guid.NewGuid().ToString("N"));
        string inputPath = Path.Combine(directory, "input.pdf");

        try {
            Directory.CreateDirectory(directory);
            File.WriteAllBytes(inputPath, BuildTwoPagePdf());

            byte[] updated = PdfMetadataEditor.UpdateMetadataToBytes(
                inputPath,
                title: "Path bytes title",
                keywords: "path,bytes");
            PdfDocumentInfo updatedInfo = PdfInspector.Inspect(updated);
            Assert.Equal("Path bytes title", updatedInfo.Properties.Title);
            Assert.Equal("Original author", updatedInfo.Properties.Author);
            Assert.Equal("Original subject", updatedInfo.Properties.Subject);
            Assert.Equal("path,bytes", updatedInfo.Properties.Keywords);
            Assert.Equal(2, updatedInfo.PageCount);

            byte[] replaced = PdfMetadataEditor.ReplaceMetadataToBytes(inputPath, new PdfDocumentProperties {
                Title = "Path bytes replacement",
                Author = "Path bytes author"
            });
            PdfDocumentInfo replacedInfo = PdfInspector.Inspect(replaced);
            Assert.Equal("Path bytes replacement", replacedInfo.Properties.Title);
            Assert.Equal("Path bytes author", replacedInfo.Properties.Author);
            Assert.Null(replacedInfo.Properties.Subject);
            Assert.Null(replacedInfo.Properties.Keywords);
            Assert.Equal(2, replacedInfo.PageCount);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public void MetadataPathInputs_WriteToOutputStreamsForWrapperPipelines() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-metadata-path-stream-" + Guid.NewGuid().ToString("N"));
        string inputPath = Path.Combine(directory, "input.pdf");

        try {
            Directory.CreateDirectory(directory);
            File.WriteAllBytes(inputPath, BuildTwoPagePdf());

            byte[] prefix = Encoding.ASCII.GetBytes("prefix");
            using var updateOutput = new MemoryStream();
            updateOutput.Write(prefix, 0, prefix.Length);

            PdfMetadataEditor.UpdateMetadata(
                inputPath,
                updateOutput,
                title: "Path stream title",
                keywords: "path,stream");

            byte[] updated = updateOutput.ToArray().Skip(prefix.Length).ToArray();
            Assert.Equal(prefix, updateOutput.ToArray().Take(prefix.Length).ToArray());
            PdfDocumentInfo updatedInfo = PdfInspector.Inspect(updated);
            Assert.Equal("Path stream title", updatedInfo.Properties.Title);
            Assert.Equal("Original author", updatedInfo.Properties.Author);
            Assert.Equal("Original subject", updatedInfo.Properties.Subject);
            Assert.Equal("path,stream", updatedInfo.Properties.Keywords);
            Assert.Equal(2, updatedInfo.PageCount);

            using var replaceOutput = new MemoryStream();
            replaceOutput.Write(prefix, 0, prefix.Length);

            PdfMetadataEditor.ReplaceMetadata(inputPath, replaceOutput, new PdfDocumentProperties {
                Title = "Path stream replacement",
                Author = "Path stream author"
            });

            byte[] replaced = replaceOutput.ToArray().Skip(prefix.Length).ToArray();
            Assert.Equal(prefix, replaceOutput.ToArray().Take(prefix.Length).ToArray());
            PdfDocumentInfo replacedInfo = PdfInspector.Inspect(replaced);
            Assert.Equal("Path stream replacement", replacedInfo.Properties.Title);
            Assert.Equal("Path stream author", replacedInfo.Properties.Author);
            Assert.Null(replacedInfo.Properties.Subject);
            Assert.Null(replacedInfo.Properties.Keywords);
            Assert.Equal(2, replacedInfo.PageCount);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    [Fact]
    public void MetadataEditor_RejectsNullInputs() {
        byte[] source = BuildTwoPagePdf();

        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.UpdateMetadata((byte[])null!));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.UpdateMetadata((Stream)null!));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.UpdateMetadata(new WriteOnlyStream()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.UpdateMetadata(source, null!, title: "x"));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.UpdateMetadata(source, new ReadOnlyStream(), title: "x"));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.UpdateMetadata(new MemoryStream(source), null!, title: "x"));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.UpdateMetadata(new MemoryStream(source), new ReadOnlyStream(), title: "x"));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.UpdateMetadata(null!, "out.pdf", title: "x"));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.UpdateMetadata("input.pdf", (string)null!, title: "x"));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.UpdateMetadata(" ", "out.pdf", title: "x"));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.UpdateMetadata("missing.pdf", " ", title: "x"));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.UpdateMetadata("input.pdf", (Stream)null!, title: "x"));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.UpdateMetadata("missing.pdf", new ReadOnlyStream(), title: "x"));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.UpdateMetadata(" ", new MemoryStream(), title: "x"));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.UpdateMetadataToBytes(null!, title: "x"));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.UpdateMetadataToBytes(" ", title: "x"));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata(source, null!));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata((byte[])null!, new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata((Stream)null!, new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata(new MemoryStream(source), null!));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.ReplaceMetadata(new WriteOnlyStream(), new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata(source, null!, new PdfDocumentProperties()));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.ReplaceMetadata(source, new ReadOnlyStream(), new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata(new MemoryStream(source), null!, new PdfDocumentProperties()));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.ReplaceMetadata(new MemoryStream(source), new ReadOnlyStream(), new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata(null!, "out.pdf", new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata("input.pdf", (string)null!, new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata("input.pdf", "out.pdf", null!));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.ReplaceMetadata(" ", "out.pdf", new PdfDocumentProperties()));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.ReplaceMetadata("missing.pdf", " ", new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata("input.pdf", (Stream)null!, new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadata("input.pdf", new MemoryStream(), null!));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.ReplaceMetadata("missing.pdf", new ReadOnlyStream(), new PdfDocumentProperties()));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.ReplaceMetadata(" ", new MemoryStream(), new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadataToBytes(null!, new PdfDocumentProperties()));
        Assert.Throws<ArgumentNullException>(() => PdfMetadataEditor.ReplaceMetadataToBytes("input.pdf", null!));
        Assert.Throws<ArgumentException>(() => PdfMetadataEditor.ReplaceMetadataToBytes(" ", new PdfDocumentProperties()));
    }

    [Fact]
    public void MetadataEditorPathOutputs_RejectDirectoryTargets() {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-pdf-metadata-output-" + Guid.NewGuid().ToString("N"));
        string inputPath = Path.Combine(directory, "input.pdf");
        string outputDirectory = Path.Combine(directory, "existing-output");

        try {
            Directory.CreateDirectory(outputDirectory);
            File.WriteAllBytes(inputPath, BuildTwoPagePdf());

            var ex = Assert.Throws<ArgumentException>(() => PdfMetadataEditor.UpdateMetadata(inputPath, outputDirectory, title: "Directory target"));
            Assert.Equal("outputPath", ex.ParamName);
            Assert.Contains("Output path refers to a directory; a file path is required.", ex.Message, StringComparison.Ordinal);
        } finally {
            if (Directory.Exists(directory)) {
                Directory.Delete(directory, recursive: true);
            }
        }
    }

    private static byte[] BuildTwoPagePdf() {
        var doc = PdfDocument.Create()
            .WithInfo(
                title: "Original title",
                author: "Original author",
                subject: "Original subject",
                keywords: "original,metadata");

        doc.Compose(compose => {
            compose.Page(page => {
                page.Size(OfficePageSizes.A4);
                page.Content(content => content.Item(column => column.Paragraph(p => p.AddText("First page"))));
            });

            compose.Page(page => {
                page.Size(new OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(500)));
                page.Content(content => content.Item(column => column.Paragraph(p => p.AddText("Second page"))));
            });
        });

        return doc.ToBytes();
    }

    private static string NormalizeExtractedText(string text) {
        return text.Replace(" ", string.Empty);
    }

    private static MemoryStream CreatePrefixedStream(byte[] pdf) {
        byte[] prefix = Encoding.ASCII.GetBytes("prefix");
        var stream = new MemoryStream();
        stream.Write(prefix, 0, prefix.Length);
        stream.Write(pdf, 0, pdf.Length);
        stream.Position = prefix.Length;
        return stream;
    }

    private sealed class WriteOnlyStream : MemoryStream {
        public override bool CanRead => false;
    }

    private sealed class ReadOnlyStream : MemoryStream {
        public override bool CanWrite => false;
    }
}
