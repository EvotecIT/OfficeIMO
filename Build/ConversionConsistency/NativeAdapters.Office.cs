using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using OfficeIMO.Word.OpenDocument;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.OpenDocument.Ods.Pdf;
using OfficeIMO.OpenDocument.Odp.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.ConversionConsistency;

internal static partial class NativeAdapters {
    private static NativeExport ExportOffice(ConsistencyCase contract, string source, ConsistencySuite suite,
        OfficeRenderingProfile profile, CancellationToken token) {
        switch (contract.Format) {
            case "docx": {
                using var document = WordDocument.Load(source);
                var imageOptions = Images<WordImageExportOptions>(suite, profile);
                var pdfOptions = new WordPdfExportOptions().RenderingProfile(profile);
                return Capture(output => document.SaveAsPdf(output, pdfOptions, token),
                    format => document.ToImages(WithFormat(imageOptions, format), token), token);
            }
            case "xlsx": {
                using var document = ExcelDocument.Load(source);
                var imageOptions = Images<ExcelImageExportOptions>(suite, profile);
                var pdfOptions = new ExcelPdfExportOptions().RenderingProfile(profile);
                return Capture(output => document.SaveAsPdf(output, pdfOptions, token),
                    format => document.ToImages(WithFormat(imageOptions, format), token), token);
            }
            case "pptx": {
                using var document = PowerPointDocument.Load(source);
                var imageOptions = Images<PowerPointImageExportOptions>(suite, profile);
                var pdfOptions = new PowerPointPdfExportOptions().RenderingProfile(profile);
                return Capture(output => document.SaveAsPdf(output, pdfOptions, token),
                    format => document.ToImages(WithFormat(imageOptions, format), token), token);
            }
            case "odt": {
                var document = OdtDocument.Load(source);
                var imageOptions = Images<WordImageExportOptions>(suite, profile);
                var pdfOptions = new WordPdfExportOptions().RenderingProfile(profile);
                OfficeConversionReport report = null!;
                using (PdfDocument pdf = document.ToPdf(new OdtPdfExportOptions { WordPdfOptions = pdfOptions, OnReport = r => report = r }, token))
                    return Capture(pdf, report,
                        format => document.ToImages(WithFormat(imageOptions, format), cancellationToken: token), token);
            }
            case "ods": {
                var document = OdsDocument.Load(source);
                var imageOptions = Images<ExcelImageExportOptions>(suite, profile);
                var pdfOptions = new ExcelPdfExportOptions().RenderingProfile(profile);
                OfficeConversionReport report = null!;
                using (PdfDocument pdf = document.ToPdf(new OdsPdfExportOptions { ExcelPdfOptions = pdfOptions, OnReport = r => report = r }, token))
                    return Capture(pdf, report,
                        format => document.ToImages(WithFormat(imageOptions, format), cancellationToken: token), token);
            }
            case "odp": {
                var document = OdpPresentation.Load(source);
                var imageOptions = Images<PowerPointImageExportOptions>(suite, profile);
                var pdfOptions = new PowerPointPdfExportOptions().RenderingProfile(profile);
                OfficeConversionReport report = null!;
                using (PdfDocument pdf = document.ToPdf(new OdpPdfExportOptions { PowerPointPdfOptions = pdfOptions, OnReport = r => report = r }, token))
                    return Capture(pdf, report,
                    format => document.ToImages(WithFormat(imageOptions, format), cancellationToken: token), token);
            }
            case "pdf": {
                byte[] bytes = File.ReadAllBytes(source);
                using var input = new MemoryStream(bytes, writable: false);
                using var document = PdfDocument.Load(input);
                var imageOptions = Images<PdfImageExportOptions>(suite, profile);
                var diagnostics = new List<string>();
                var details = new List<string>();
                NativeExport exported = Capture(bytes, format => {
                    imageOptions.Format = format;
                    OfficeConversionReport report = null!;
                    imageOptions.OnReport = r => report = r;
                    IReadOnlyList<OfficeImageExportResult> pages = document.ToImages(imageOptions, token);
                    diagnostics.AddRange(report.Diagnostics.Select(item => item.Code));
                    details.AddRange(report.Diagnostics.Select(item => item.Code + ": " + item.Message + " [" + item.Location + "]"));
                    return pages.Select((page, index) => {
                        if (!OfficeImageReader.TryValidateContent(page.Bytes, format.GetFileExtension(), out OfficeImageInfo info))
                            throw new InvalidDataException("The PDF image export returned an invalid " + format + " payload.");
                        return new OfficeImageExportResult(format, info.Width, info.Height, page.Bytes, name: "Page " + (index + 1));
                    }).ToArray();
                }, diagnostics, token);
                return exported with { DiagnosticDetails = details };
            }
            default: return ExportOther(contract, source, suite, profile, token);
        }
    }

    private static T WithFormat<T>(T options, OfficeImageExportFormat format) where T : OfficeImageExportOptions {
        var copy = (T)options.Clone();
        copy.Format = format;
        return copy;
    }

    private static T Images<T>(ConsistencySuite suite, OfficeRenderingProfile profile) where T : OfficeImageExportOptions, new() {
        var options = new T { Scale = suite.Dpi / 96D, BackgroundColor = OfficeColor.White };
        options.UseRenderingProfile(profile);
        return options;
    }

    // Serialize through the public adapter so the evidence includes writer-stage diagnostics.
    private static NativeExport Capture(Func<Stream, OfficeConversionReport> save,
        Func<OfficeImageExportFormat, IReadOnlyList<OfficeImageExportResult>> images, CancellationToken token) {
        using var output = new MemoryStream();
        OfficeConversionReport report = save(output);
        return Capture(output.ToArray(), images, report.Diagnostics.Select(item => item.Code).ToList(), token) with {
            DiagnosticDetails = report.Diagnostics.Select(item => item.Code + ": " + item.Message + " [" + item.Format + "]").ToList()
        };
    }

    // Materialize while the native document is open; do not retain a delegate over a disposed package.
    private static NativeExport Capture(PdfDocument pdf, OfficeConversionReport report,
        Func<OfficeImageExportFormat, IReadOnlyList<OfficeImageExportResult>> images, CancellationToken token) {
        byte[] bytes = pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }, token);
        // Shared ODF codes describe the loss category; keep the feature in the
        // acceptance key so allowing known worksheet approximations stays narrow.
        return Capture(bytes, images, report.Diagnostics.Select(item =>
            item.Code == "ODF_APPROXIMATED" ? item.Code + ":" + item.Location : item.Code).ToList(), token) with {
            DiagnosticDetails = report.Diagnostics.Select(item => item.Code + ": " + item.Message + " [" + item.Location + "]").ToList()
        };
    }

    private static NativeExport Capture(PdfDocumentConversionResult pdf,
        Func<OfficeImageExportFormat, IReadOnlyList<OfficeImageExportResult>> images, CancellationToken token) {
        byte[] bytes = pdf.ToBytes(token);
        return Capture(bytes, images, pdf.Report.Warnings.Select(item => item.Code).ToList(), token) with {
            DiagnosticDetails = pdf.Report.Warnings.Select(item => item.Code + ": " + item.Message + " [" + item.Source + "]").ToList()
        };
    }

    private static NativeExport Capture(byte[] pdf, Func<OfficeImageExportFormat, IReadOnlyList<OfficeImageExportResult>> images,
        List<string> diagnostics, CancellationToken token) {
        var results = new Dictionary<OfficeImageExportFormat, IReadOnlyList<OfficeImageExportResult>>();
        foreach (OfficeImageExportFormat format in ComparedImageFormats.All) {
            token.ThrowIfCancellationRequested();
            results.Add(format, images(format));
        }
        return new NativeExport(pdf, format => results[format], diagnostics);
    }
}
