using OfficeIMO.Archives;
using OfficeIMO.Excel;
using OfficeIMO.OpenDocument;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.Tests;

public sealed class OfficeDocumentPasswordTests {
    private const string Password = "synthetic-pass"; // Classic XLS accepts at most 15 characters.

    [Theory]
    [InlineData("docx", OfficeLimitOwners.Word)]
    [InlineData("xlsx", OfficeLimitOwners.Excel)]
    [InlineData("xls", OfficeLimitOwners.Excel)]
    [InlineData("pptx", OfficeLimitOwners.PowerPoint)]
    [InlineData("ppt", OfficeLimitOwners.PowerPoint)]
    [InlineData("odt", OfficeLimitOwners.OpenDocument)]
    [InlineData("pdf", OfficeLimitOwners.Pdf)]
    [InlineData("7z", OfficeLimitOwners.Archives)]
    public void EveryFormatReportsAMissingAndAWrongPasswordTheSameWay(string format, string owner) {
        byte[] bytes = CreateProtected(format);

        OfficePasswordException missing = Assert.Throws<OfficePasswordException>(() => Open(format, bytes, null));
        Assert.Equal((owner, OfficePasswordFailureReason.Required), (missing.Owner, missing.Reason));

        OfficePasswordException wrong = Assert.Throws<OfficePasswordException>(() => Open(format, bytes, "wrong"));
        Assert.Equal((owner, OfficePasswordFailureReason.Incorrect), (wrong.Owner, wrong.Reason));

        Open(format, bytes, Password);
    }

    private static byte[] CreateProtected(string format) {
        using var output = new MemoryStream();
        switch (format) {
            case "docx":
                using (var document = WordDocument.Create()) {
                    document.AddParagraph("text");
                    document.Save(output, new WordSaveOptions { Password = Password });
                }
                break;
            case "xlsx" or "xls":
                using (var document = ExcelDocument.Create()) {
                    document.AddSheet("Data").Cell(1, 1).Value("text");
                    document.Save(output, new ExcelSaveOptions { Password = Password, Format = format == "xls" ? ExcelFileFormat.Xls : ExcelFileFormat.Xlsx });
                }
                break;
            case "pptx" or "ppt":
                using (var document = PowerPointDocument.Create()) {
                    document.AddSlide();
                    document.Save(output, new PowerPointSaveOptions { Password = Password, Format = format == "ppt" ? PowerPointFileFormat.Ppt : PowerPointFileFormat.Pptx });
                }
                break;
            case "odt":
                using (var document = OdtDocument.Create()) {
                    document.AddParagraph("text");
                    document.Save(output, new OdfSaveOptions { Encryption = new OdfEncryptionOptions { Password = Password } });
                }
                break;
            case "pdf":
                using (var document = PdfDocument.Create(new PdfCreateOptions().Encryption(Password, "owner"))) {
                    document.Compose(builder => builder.Content(content => content.Paragraph("text")));
                    document.Save(output);
                }
                break;
            case "7z":
                using (ArchiveWriter archive = ArchiveWriter.Create(output, ArchiveFormat.SevenZip,
                    new SevenZipArchiveWriterOptions { Compression = ArchiveCompression.Lzma2, Password = Password, LeaveOpen = true })) {
                    archive.Add(ArchiveWriteEntry.File("a.txt", [1, 2, 3]));
                    archive.Complete();
                }
                break;
        }
        return output.ToArray();
    }

    private static void Open(string format, byte[] bytes, string? password) {
        using var input = new MemoryStream(bytes, writable: false);
        switch (format) {
            case "docx": WordDocument.Load(input, new WordLoadOptions { Password = password }).Dispose(); break;
            case "xlsx" or "xls": ExcelDocument.Load(input, new ExcelLoadOptions { Password = password }).Dispose(); break;
            case "pptx" or "ppt": PowerPointDocument.Load(input, new PowerPointLoadOptions { Password = password }).Dispose(); break;
            case "odt": OdtDocument.Load(input, new OdfLoadOptions { Password = password }).Dispose(); break;
            case "pdf": PdfDocument.Load(input, new PdfLoadOptions { Password = password }).ExtractText(); break;
            case "7z":
                using (ArchiveReader archive = ArchiveReader.Open(input, new ArchiveReaderOptions { Password = password })) archive.ReadFiles();
                break;
        }
    }
}
