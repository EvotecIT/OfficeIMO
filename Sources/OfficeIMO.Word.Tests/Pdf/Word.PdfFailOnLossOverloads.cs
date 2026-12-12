using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    public static TheoryData<string> PdfLossOverloads => new() {
        "ToPdf", "ToPdfAsync", "SaveAsPdf(path)", "SaveAsPdf(stream)", "SaveAsPdfAsync(path)", "SaveAsPdfAsync(stream)"
    };

    [Theory]
    [MemberData(nameof(PdfLossOverloads))]
    public async Task SaveAsPdf_FailOnLoss_IsHonouredByEveryOverload(string overload) {
        using WordDocument document = CreateFieldCacheDiagnosticDocument();
        WordParagraph paragraph = AddFieldCacheDiagnosticParagraph(document, "body");
        AppendDiagnosticField(paragraph, complex: true, " LISTNUM CustomHeadings \\l 5 ", cache: "missing");
        WordPdfExportOptions options = FieldCacheDiagnosticOptions();
        options.LossPolicy = OfficeLossPolicy.Fail;
        string path = Path.Combine(Path.GetTempPath(), "officeimo-failonloss-" + Guid.NewGuid().ToString("N") + ".pdf");
        try {
            await Assert.ThrowsAnyAsync<OfficeConversionException>(async () => {
                switch (overload) {
                    case "ToPdf": document.ToPdf(options, out _).Dispose(); break;
                    case "ToPdfAsync": (await document.ToPdfAsync(options)).Value.Dispose(); break;
                    case "SaveAsPdf(path)": document.SaveAsPdf(path, options); break;
                    case "SaveAsPdf(stream)": using (var stream = new MemoryStream()) document.SaveAsPdf(stream, options); break;
                    case "SaveAsPdfAsync(path)": await document.SaveAsPdfAsync(path, options); break;
                    case "SaveAsPdfAsync(stream)": using (var stream = new MemoryStream()) await document.SaveAsPdfAsync(stream, options); break;
                    default: throw new ArgumentOutOfRangeException(nameof(overload));
                }
            });
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
