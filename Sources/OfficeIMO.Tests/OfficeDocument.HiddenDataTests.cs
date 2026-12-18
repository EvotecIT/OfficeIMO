using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.Tests;

public sealed class OfficeDocumentHiddenDataTests {
    [Theory]
    [InlineData("shared.docx", OfficeHiddenDataKinds.DocumentProperties)]
    [InlineData("shared.xlsx", OfficeHiddenDataKinds.DocumentProperties)]
    [InlineData("shared.pptx", OfficeHiddenDataKinds.DocumentProperties)]
    [InlineData("shared.jpg", OfficeHiddenDataKinds.ImageMetadata)]
    public void FileRemovalRoutesToTheFormatOwnerAndLeavesTheInputUnchanged(string name, OfficeHiddenDataKinds expected) {
        string root = Directory.CreateTempSubdirectory("officeimo-hidden-data-").FullName;
        try {
            string input = Path.Combine(root, name);
            Create(input);
            byte[] original = File.ReadAllBytes(input);

            OfficeHiddenDataReport found = OfficeDocument.Inspect(input, new OfficeInspectOptions { IncludeContent = false, IncludeHiddenData = true }).HiddenData!;
            Assert.Contains(found.Findings, finding => finding.Kind == expected && finding.Outcome == OfficeHiddenDataOutcome.Found);

            string output = Path.Combine(root, "clean" + Path.GetExtension(name));
            OfficeHiddenDataReport removed = OfficeDocument.RemoveHiddenData(input, output);
            Assert.Contains(removed.Findings, finding => finding.Kind == expected && finding.Outcome == OfficeHiddenDataOutcome.Removed);
            Assert.Equal(original, File.ReadAllBytes(input));
            Assert.Equal((input, output), (removed.Path, removed.OutputPath));
            Assert.Throws<IOException>(() => OfficeDocument.RemoveHiddenData(input, output, fileConflict: OfficeFileConflictPolicy.Fail));

            using var stream = File.OpenRead(output);
            OfficeHiddenDataReport after = OfficeDocument.Inspect(stream, output, new OfficeInspectOptions { IncludeContent = false, IncludeHiddenData = true }).HiddenData!;
            Assert.DoesNotContain(after.Findings, finding => finding.Kind == expected);
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

    [Fact]
    public void InspectionOpensAPasswordProtectedPdfWithTheReaderPassword() {
        string root = Directory.CreateTempSubdirectory("officeimo-hidden-data-locked-").FullName;
        try {
            string path = Path.Combine(root, "protected.pdf");
            using (var document = PdfDocument.Create(new PdfCreateOptions()
                .Encryption(new PdfStandardEncryptionOptions("synthetic-open")))) {
                document.Compose(builder => builder.Content(content => content.Paragraph("Protected hidden data")));
                document.Save(path, new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            }
            var options = new OfficeInspectOptions { IncludeContent = false, IncludeSummary = true, IncludeHiddenData = true };
            options.Reader.OpenPassword = "synthetic-open";

            OfficeDocumentInfo info = OfficeDocument.Inspect(path, options);

            Assert.NotNull(info.HiddenData);
            Assert.Equal(1, info.PageCount);
        } finally { Directory.Delete(root, true); }
    }

    [Theory]
    [InlineData("shared.docx", OfficeHiddenDataKinds.DocumentProperties)]
    [InlineData("shared.pdf", OfficeHiddenDataKinds.DocumentProperties)]
    [InlineData("shared.png", OfficeHiddenDataKinds.ImageMetadata)]
    public void BytesInspectionRoutesToTheFormatOwner(string name, OfficeHiddenDataKinds expected) {
        byte[] data = CreateBytes(name);

        OfficeHiddenDataReport report = OfficeDocument.InspectHiddenData(data, name);

        Assert.Contains(report.Findings, finding => finding.Kind == expected && finding.Outcome == OfficeHiddenDataOutcome.Found);
        OfficeHiddenDataResult removed = OfficeDocument.RemoveHiddenData(data, name);
        Assert.DoesNotContain(OfficeDocument.InspectHiddenData(removed.ToArray(), name).Findings, finding => finding.Kind == expected);
    }

    private static byte[] CreateBytes(string name) {
        switch (Path.GetExtension(name)) {
            case ".docx":
                using (var stream = new MemoryStream()) {
                    using (WordDocument document = WordDocument.Create(stream)) {
                        document.Properties.Author = "Private Author";
                        document.AddParagraph("Shared text");
                        document.Save();
                    }
                    return stream.ToArray();
                }
            case ".pdf":
                using (PdfDocument pdf = PdfDocument.Create()) {
                    pdf.Compose(builder => builder.Content(content => content.Paragraph("Shared text")));
                    pdf.ReplaceProperties(new PdfDocumentProperties { Author = "Private Author" });
                    return pdf.ToBytes();
                }
            default:
                byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
                OfficeImageMetadata metadata = OfficeImageMetadata.Read(png);
                metadata.SetExifValue(OfficeExifTag.GPSLatitudeRef, "N");
                return OfficeImageMetadata.Apply(png, metadata);
        }
    }

    private static void Create(string path) {
        switch (Path.GetExtension(path)) {
            case ".docx":
                using (WordDocument document = WordDocument.Create(path)) {
                    document.Properties.Author = "Private Author";
                    document.AddParagraph("Shared text");
                    document.Save();
                }
                break;
            case ".xlsx":
                using (ExcelDocument document = ExcelDocument.Create(path)) {
                    document.Properties.Author = "Private Author";
                    document.AddSheet("Data").Cell(1, 1).Value("Shared text");
                    document.Save();
                }
                break;
            case ".pptx":
                using (PowerPointDocument presentation = PowerPointDocument.Create(path)) {
                    presentation.Properties.Author = "Private Author";
                    presentation.AddSlide();
                    presentation.Save();
                }
                break;
            default:
                byte[] jpeg = OfficeJpegCodec.Encode(new OfficeRasterImage(1, 1, OfficeColor.White));
                OfficeImageMetadata metadata = OfficeImageMetadata.Read(jpeg);
                metadata.SetExifValue(OfficeExifTag.GPSLatitudeRef, "N");
                File.WriteAllBytes(path, OfficeImageMetadata.Apply(jpeg, metadata));
                break;
        }
    }
}
