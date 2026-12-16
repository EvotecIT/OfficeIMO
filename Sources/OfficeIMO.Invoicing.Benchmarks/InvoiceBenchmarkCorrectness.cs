using OfficeIMO.Benchmarks;
using OfficeIMO.Invoicing.Validation;
using OfficeIMO.Pdf;

namespace OfficeIMO.Invoicing.Benchmarks;

internal static class InvoiceBenchmarkCorrectness {
    /// <summary>Runs one operation's correctness check outside timing and records the outcome for the evidence catalog.</summary>
    internal static void Record(string caseName, string detail, Action validate) {
        try {
            validate();
        } catch (Exception exception) {
            BenchmarkOutputValidationLog.Failed("OfficeIMO", detail + ": " + exception.Message, caseName);
            throw;
        }

        BenchmarkOutputValidationLog.Passed("OfficeIMO", detail, caseName);
    }

    internal static void Write(byte[] xml, InvoiceBenchmarkCorpus corpus) {
        if (!xml.SequenceEqual(corpus.Xml))
            throw new InvalidDataException("The XML write workload did not reproduce the canonical equivalent corpus.");
        Read(InvoiceParser.Read(xml), corpus);
    }

    internal static void Read(InvoiceReadResult result, InvoiceBenchmarkCorpus corpus) {
        if (!result.HasCompleteMapping ||
            !InvoiceSerializer.ToBytes(result.Invoice, InvoiceBenchmarkCorpus.Contract).SequenceEqual(corpus.Xml))
            throw new InvalidDataException("The XML workload did not preserve the equivalent invoice corpus.");
    }

    internal static void Rules(InvoiceValidationReport report) {
        if (report.SchemaStatus != InvoiceValidationStatus.Passed || report.BusinessRulesStatus != InvoiceValidationStatus.Passed || !report.IsValid)
            throw new InvalidDataException("The rules workload did not pass the pinned Factur-X schema and business rules: " + string.Join("; ", report.Diagnostics.Select(item => item.Code + " " + item.Message)));
    }

    internal static void Pdf(byte[] pdf, byte[] xml) {
        PdfDocument document = PdfDocument.Load(new MemoryStream(pdf, writable: false));
        if (!document.Attachments.Extract().Single().Bytes.SequenceEqual(xml))
            throw new InvalidDataException("The PDF workload did not embed the exact equivalent XML corpus.");
        string text = document.ExtractText();
        if (!text.Contains(InvoiceBenchmarkCorpus.Marker, StringComparison.Ordinal) || !text.Contains("日本語", StringComparison.Ordinal) || !text.Contains("العربية", StringComparison.Ordinal))
            throw new InvalidDataException("The PDF workload did not preserve representative visible multilingual text.");
    }
}
