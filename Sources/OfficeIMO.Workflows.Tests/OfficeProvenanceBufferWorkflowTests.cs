using System.Text;
using OfficeIMO.Excel;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;
using OfficeIMO.Provenance;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows.Tests;

public sealed partial class OfficeProvenanceWorkflowTests {
    [Fact]
    public void BrowserQualifiedFormatMatrixUsesTheSharedCatalogAndRealOwnerArtifacts() {
        using var scope = new TempScope();
        var image = new OfficeRasterImage(2, 2, OfficeColor.CornflowerBlue);
        byte[] jpeg = OfficeJpegCodec.Encode(image);
        byte[] png = OfficePngWriter.Encode(image);
        byte[] webp = OfficeWebpCodec.Encode(image);
        byte[] avif = OfficeRasterImageEncoder.Encode(image, OfficeImageExportFormat.Avif);
        byte[] heic = Encoding.ASCII.GetBytes("\0\0\0\u0018ftypheic\0\0\0\0mif1heic\0\0\0\u0008meta");
        byte[] pdf = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Qualified PDF")).ToBytes();

        string wordPath = Path.Combine(scope.Path, "qualified.docx");
        using (WordDocument document = WordDocument.Create(wordPath)) {
            document.AddParagraph("Qualified Word document");
            document.Save();
        }
        string excelPath = Path.Combine(scope.Path, "qualified.xlsx");
        using (ExcelDocument document = ExcelDocument.Create(excelPath)) {
            document.AddSheet("Data").Cell(1, 1).Value("Qualified workbook");
            document.Save();
        }
        string powerPointPath = Path.Combine(scope.Path, "qualified.pptx");
        using (PowerPointDocument presentation = PowerPointDocument.Create(powerPointPath)) {
            presentation.AddSlide().AddTextBox("Qualified presentation",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(60));
            presentation.Save();
        }

        var cases = new[] {
            (Name: "qualified.avif", Data: avif, Format: OfficeProvenanceAssetFormat.Avif),
            (Name: "qualified.heic", Data: heic, Format: OfficeProvenanceAssetFormat.Heic),
            (Name: "qualified.heif", Data: heic, Format: OfficeProvenanceAssetFormat.Heic),
            (Name: "qualified.jpeg", Data: jpeg, Format: OfficeProvenanceAssetFormat.Jpeg),
            (Name: "qualified.jpg", Data: jpeg, Format: OfficeProvenanceAssetFormat.Jpeg),
            (Name: "qualified.png", Data: png, Format: OfficeProvenanceAssetFormat.Png),
            (Name: "qualified.webp", Data: webp, Format: OfficeProvenanceAssetFormat.Webp),
            (Name: "qualified.pdf", Data: pdf, Format: OfficeProvenanceAssetFormat.Pdf),
            (Name: "qualified.docx", Data: File.ReadAllBytes(wordPath), Format: OfficeProvenanceAssetFormat.ZipPackage),
            (Name: "qualified.xlsx", Data: File.ReadAllBytes(excelPath), Format: OfficeProvenanceAssetFormat.ZipPackage),
            (Name: "qualified.pptx", Data: File.ReadAllBytes(powerPointPath), Format: OfficeProvenanceAssetFormat.ZipPackage)
        };
        var keepAll = new OfficeProvenanceRemovalOptions {
            RemoveC2paManifests = false,
            RemoveExternalC2paReferences = false,
            RemoveAiSourceMetadata = false
        };

        Assert.Equal(OfficeProvenanceWorkflowCatalog.BrowserExtensions, OfficeProvenanceBufferWorkflow.SupportedExtensions);
        Assert.Equal(cases.Select(item => Path.GetExtension(item.Name)).OrderBy(item => item, StringComparer.Ordinal),
            OfficeProvenanceWorkflowCatalog.BrowserExtensions);
        foreach (var testCase in cases) {
            OfficeProvenanceReport inspection = OfficeProvenanceBufferWorkflow.Inspect(testCase.Data, testCase.Name);
            OfficeProvenanceRemovalResult removal = OfficeProvenanceBufferWorkflow.Remove(testCase.Data, testCase.Name, keepAll);

            Assert.Equal(testCase.Format, inspection.Format);
            Assert.Equal(testCase.Format, removal.After.Format);
            Assert.False(removal.WasChanged);
            Assert.Equal(testCase.Data, removal.ToBytes());
        }
    }

    [Fact]
    public async Task UnchangedPdfChargesEachActualInspectionOnceInBothWorkflowHosts() {
        using var scope = new TempScope();
        string path = Path.Combine(scope.Path, "unchanged.pdf");
        const long expanded = 512;
        byte[] bytes = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Keep this attachment."))
            .AttachFile(new PdfEmbeddedFile("claim.c2pa", new byte[expanded], "application/c2pa", PdfAssociatedFileRelationship.C2paManifest)).ToBytes();
        File.WriteAllBytes(path, bytes);
        var owner = PdfProvenance.Remove(bytes, new OfficeProvenanceRemovalOptions { RemoveC2paManifests = false });
        Assert.Same(owner.Before, owner.After);
        Assert.Single(owner.Before.Evidence);
        var options = new OfficeProvenanceRemovalOptions { RemoveC2paManifests = false, Limits = { MaxExpandedContainerBytes = 2 * expanded } };
        Assert.Equal(bytes, OfficeProvenanceBufferWorkflow.Remove(bytes, "unchanged.pdf", options).ToBytes());
        options.Limits.MaxExpandedContainerBytes--;
        var limit = Assert.Throws<OfficeLimitExceededException>(() => OfficeProvenanceBufferWorkflow.Remove(bytes, "unchanged.pdf", options));
        Assert.Equal(nameof(PdfReadLimits.MaxDecodedStreamBytes), limit.LimitName);
        var request = new OfficeProvenanceWorkflowRequest {
            Operation = OfficeProvenanceWorkflowOperation.Remove, InputPath = path,
            OutputPath = Path.Combine(scope.Path, "copy.pdf")
        };
        // The path host also performs an initial workflow inspection before calling the owner.
        request.Removal.Limits.MaxExpandedContainerBytes = 3 * expanded;
        request.Removal.RemoveC2paManifests = false;
        var result = await new OfficeWorkflowRunner().RunProvenanceAsync(request);
        Assert.True(result.Succeeded, result.Summary);
        Assert.Equal(bytes, File.ReadAllBytes(request.OutputPath));
    }
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void BufferWorkflowBudgetsFinalReinspectionWithoutMutatingCallerLimits(bool embeddedCarrier) {
        using var scope = new TempScope();
        string path = Path.Combine(scope.Path, "budget.docx");
        using (var document = WordDocument.Create(path)) {
            document.AddParagraph("Budgeted document");
            if (embeddedCarrier) document.AddParagraph().AddImage(Path.Combine(AppContext.BaseDirectory, "samples", "provenance-demo.png"));
            document.Save();
        }
        byte[] bytes = File.ReadAllBytes(path);
        var ownerResult = WordDocument.RemoveProvenance(bytes, "budget.docx");
        // These small packages contain XML and a PNG, so inspection expands every entry once. A PNG that
        // carries provenance is decoded once to validate its carriers; a carrier-free PNG is not decoded.
        static long InspectionBytes(byte[] package) {
            using var stream = new MemoryStream(package);
            using var archive = new System.IO.Compression.ZipArchive(stream);
            long total = 0;
            foreach (var entry in archive.Entries) {
                total += entry.Length;
                using var content = new MemoryStream();
                using (Stream entryStream = entry.Open()) entryStream.CopyTo(content);
                byte[] data = content.ToArray();
                if (data.AsSpan().StartsWith(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }) && HasPngProvenanceCarrier(data))
                    total += PngDecodeBytes(data);
            }
            return total;
        }
        static bool HasPngProvenanceCarrier(byte[] png) {
            for (int offset = 8; offset + 12 <= png.Length;) {
                int length = System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(png.AsSpan(offset));
                ReadOnlySpan<byte> type = png.AsSpan(offset + 4, 4);
                if (type.SequenceEqual("caBX"u8) ||
                    type.SequenceEqual("iTXt"u8) && png.AsSpan(offset + 8, length).StartsWith("XML:com.adobe.xmp\0"u8)) return true;
                offset += 12 + length;
            }
            return false;
        }
        // Non-interlaced PNG validation holds the unfiltered scanlines plus the current and previous rows.
        static long PngDecodeBytes(byte[] png) {
            int width = System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(png.AsSpan(16));
            int height = System.Buffers.Binary.BinaryPrimitives.ReadInt32BigEndian(png.AsSpan(20));
            Assert.Equal(0, png[28]);
            int channels = png[25] switch { 2 => 3, 4 => 2, 6 => 4, _ => 1 };
            long stride = ((long)width * channels * png[24] + 7) / 8;
            return (stride + 1) * height + 2 * stride;
        }
        long reopenBytes = InspectionBytes(ownerResult.ToBytes());
        long ownerBytes = InspectionBytes(bytes) + reopenBytes;
        Assert.True(ownerBytes > 0);
        Assert.True(reopenBytes > 0);
        var ownerLimits = new OfficeProvenanceRemovalOptions { Limits = { MaxExpandedContainerBytes = ownerBytes - 1 } };
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordDocument.RemoveProvenance(bytes, "budget.docx", ownerLimits));
        Assert.Equal(ownerBytes - 1, ownerLimits.Limits.MaxExpandedContainerBytes);
        ownerLimits.Limits.MaxExpandedContainerBytes++;
        Assert.Equal(ownerResult.ToBytes(), WordDocument.RemoveProvenance(bytes, "budget.docx", ownerLimits).ToBytes());
        var limits = new OfficeProvenanceRemovalOptions { Limits = { MaxExpandedContainerBytes = ownerBytes + reopenBytes - 1 } };
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => OfficeProvenanceBufferWorkflow.Remove(bytes, "budget.docx", limits));
        Assert.Equal(ownerBytes + reopenBytes - 1, limits.Limits.MaxExpandedContainerBytes);
        limits.Limits.MaxExpandedContainerBytes++;
        var result = OfficeProvenanceBufferWorkflow.Remove(bytes, "budget.docx", limits);
        Assert.Equal(embeddedCarrier, result.WasChanged);
        Assert.Equal(ownerResult.ToBytes(), result.ToBytes());
        Assert.Equal(ownerBytes + reopenBytes, limits.Limits.MaxExpandedContainerBytes);
        Assert.Equal(File.ReadAllBytes(path), bytes);
    }

    [Fact]
    public void BufferWorkflowUsesPackageOwnersAndPreservesUnchangedDocuments() {
        using var scope = new TempScope();
        string word = Path.Combine(scope.Path, "report.docx");
        using (var document = WordDocument.Create(word)) {
            document.AddParagraph("Preserved content"); document.Save();
        }
        string excel = Path.Combine(scope.Path, "report.xlsx");
        using (var document = ExcelDocument.Create(excel)) {
            document.AddSheet("Data").Cell(1, 1).Value("Preserved content"); document.Save();
        }
        string deck = Path.Combine(scope.Path, "report.pptx");
        using (var presentation = PowerPointDocument.Create(deck)) {
            presentation.AddSlide().AddTextBox("Preserved content",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(300),global::OfficeIMO.OfficeLength.Points(60)); presentation.Save();
        }
        foreach (string path in new[] { word, excel, deck }) {
            byte[] bytes = File.ReadAllBytes(path);
            var report = OfficeProvenanceBufferWorkflow.Inspect(bytes, Path.GetFileName(path));
            Assert.Empty(report.Evidence);
            var result = OfficeProvenanceBufferWorkflow.Remove(bytes, Path.GetFileName(path));
            Assert.False(result.WasChanged);
            Assert.Equal(bytes, result.ToBytes());
            Assert.Equal(report.Format, result.After.Format);
        }
        Assert.Throws<InvalidDataException>(() => OfficeProvenanceBufferWorkflow.Inspect(File.ReadAllBytes(word), "renamed.xlsx"));
    }
    [Fact]
    public void BufferWorkflowRetainsTheOwnersEffectiveOutputAndEmbeddedLimits() {
        string sample = Path.Combine(AppContext.BaseDirectory, "samples", "provenance-demo.png");
        var small = OfficeProvenanceBufferWorkflow.Remove(File.ReadAllBytes(sample), "sample.png", new OfficeProvenanceRemovalOptions { MaxOutputBytes = 1_000_000 });
        Assert.True(small.WasChanged); Assert.Empty(small.After.Evidence);
        using var scope = new TempScope();
        string path = Path.Combine(scope.Path, "embedded.docx");
        using (var document = WordDocument.Create(path)) {
            document.AddParagraph().AddImage(sample); document.Save();
        }
        byte[] original = File.ReadAllBytes(path);
        Assert.NotEmpty(OfficeProvenanceBufferWorkflow.Inspect(original, "embedded.docx").Evidence);
        var disabled = new OfficeProvenanceRemovalOptions { Limits = { ProcessEmbeddedAssets = false } };
        var unchanged = OfficeProvenanceBufferWorkflow.Remove(original, "embedded.docx", disabled);
        Assert.False(unchanged.WasChanged); Assert.Equal(original, unchanged.ToBytes());
        var bounded = new OfficeProvenanceRemovalOptions { Limits = { MaxEmbeddedAssets = 1 }, MaxEmbeddedAssets = 20 };
        Assert.True(OfficeProvenanceBufferWorkflow.Remove(original, "embedded.docx", bounded).WasChanged);
    }

}
