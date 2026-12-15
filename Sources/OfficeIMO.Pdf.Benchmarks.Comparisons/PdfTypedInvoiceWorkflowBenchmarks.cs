using BenchmarkDotNet.Attributes;
using OfficeIMO.Invoicing.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>Measures OfficeIMO's complete typed invoice-to-electronic-PDF workflow without competitor ranking.</summary>
[MemoryDiagnoser]
public class PdfTypedInvoiceWorkflowBenchmarks {
    private InvoiceComparisonScenario _scenario = null!;

    [GlobalSetup]
    public void Setup() {
        BenchmarkAffinityGuard.Validate();
        _scenario = InvoiceComparisonScenario.Create();
        PdfInvoiceDocument snapshot = _scenario.CreateTypedSnapshot();
        byte[] pdf = snapshot.ToPdf(new InvoicePdfExportOptions { PdfOptions = _scenario.PdfOptions }).ToBytes();
        PdfBenchmarkValidation.Record(
            "OfficeIMO",
            nameof(TypedElectronicInvoicePdf),
            "reopened with PdfPig: 2 pages, every required invoice text, 5:1 logo; the single CII attachment matches the generated XML bytes",
            () => {
                PdfInvoiceComparisonValidation.Validate(pdf, _scenario, nameof(TypedElectronicInvoicePdf));
                PdfExtractedAttachment attachment = AssertSingleAttachment(pdf);
                if (!attachment.Bytes.SequenceEqual(snapshot.ToXmlBytes()))
                    throw new InvalidDataException("The typed workflow PDF did not preserve the generated CII attachment bytes.");
            });
    }

    [Benchmark]
    [BenchmarkCategory("library:OfficeIMO", "case:TypedElectronicInvoicePdf")]
    public byte[] TypedElectronicInvoicePdf() => Generate();

    private byte[] Generate() => _scenario.CreateTypedSnapshot().ToPdf(new InvoicePdfExportOptions { PdfOptions = _scenario.PdfOptions }).ToBytes();

    private static PdfExtractedAttachment AssertSingleAttachment(byte[] pdf) {
        using var input = new MemoryStream(pdf, writable: false);
        using PdfDocument document = PdfDocument.Load(input);
        IReadOnlyList<PdfExtractedAttachment> attachments = document.Attachments.Extract();
        if (attachments.Count != 1) throw new InvalidDataException($"Expected one CII attachment, found {attachments.Count}.");
        return attachments[0];
    }
}
