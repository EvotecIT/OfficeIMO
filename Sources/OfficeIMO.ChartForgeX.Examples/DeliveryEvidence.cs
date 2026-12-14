using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Visio;
using OfficeIMO.Word;

namespace OfficeIMO.ChartForgeX.Examples;

internal static class DeliveryEvidence {
    private static readonly JsonSerializerOptions JsonOptions = new() {
        WriteIndented = true, Converters = { new JsonStringEnumConverter() }
    };

    public static void RenderSavedDocuments(string output) {
        using (var document = WordDocument.Load(Path.Combine(output, "service-review.docx"))) {
            SaveImages(output, "word-layout", document.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Png }));
            SaveImages(output, "word-layout", document.ToImages(new WordImageExportOptions { Format = OfficeImageExportFormat.Svg }));
        }
        using (var document = ExcelDocument.Load(Path.Combine(output, "service-review.xlsx")))
            SaveImages(output, "excel-layout", document.ToImages(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Gridlines = null }));
        using (var document = PowerPointDocument.Load(Path.Combine(output, "service-review.pptx")))
            SaveImages(output, "powerpoint-layout", document.ToImages(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Png }));
        using var pdf = PdfDocument.Load(Path.Combine(output, "service-review.pdf"));
        SavePdfImages(output, pdf);
        var visio = VisioDocument.Load(Path.Combine(output, "service-delivery.vsdx"));
        SaveImages(output, "visio-layout", visio.ToImages(new VisioImageExportOptions { Format = OfficeImageExportFormat.Png }));
        SaveImages(output, "visio-layout", visio.ToImages(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg }));
    }

    private static void SavePdfImages(string output, PdfDocument document) {
        OfficeConversionReport report = null!;
        IReadOnlyList<OfficeImageExportResult> images = document.ToImages(new() { OnReport = r => report = r });
        if (images.Count == 0) throw new InvalidOperationException("The saved PDF did not render an image.");
        var pages = new List<object>();
        for (int index = 0; index < images.Count; index++) {
            byte[] bytes = images[index].Bytes;
            if (!OfficeImageReader.TryValidateContent(bytes, ".png", out OfficeImageInfo info))
                throw new InvalidDataException("The saved PDF preview is not a valid PNG.");
            string fileName = "saved-pdf-" + (index + 1).ToString("D2") + ".png";
            File.WriteAllBytes(Path.Combine(output, fileName), bytes);
            pages.Add(new { File = fileName, info.Width, info.Height });
        }
        SaveJson(Path.Combine(output, "saved-pdf-png.json"), new { Pages = pages, report.Diagnostics });
    }

    private static void SaveImages(string output, string route, IReadOnlyList<OfficeImageExportResult> images) {
        if (images.Count == 0) throw new InvalidOperationException(route + " did not render a saved document image.");
        var reports = new List<object>();
        for (int index = 0; index < images.Count; index++) {
            var image = images[index];
            string fileName = route + "-" + (index + 1).ToString("D2") +
                (image.Format == OfficeImageExportFormat.Svg ? ".svg" : ".png");
            File.WriteAllBytes(Path.Combine(output, fileName), image.Bytes);
            reports.Add(new { File = fileName, image.Width, image.Height, image.Diagnostics });
        }
        SaveJson(Path.Combine(output, route + "-" + images[0].Format.ToString().ToLowerInvariant() + ".json"), reports);
    }

    public static void SaveJson<T>(string path, T value) => File.WriteAllText(path, JsonSerializer.Serialize(value, JsonOptions));
}
