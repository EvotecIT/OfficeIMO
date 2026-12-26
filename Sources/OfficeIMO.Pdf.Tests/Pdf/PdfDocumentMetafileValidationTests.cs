using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDocumentMetafileValidationTests {
    [Fact]
    public void TryValidateImageBytes_AcceptsAMetafileThatImagePlacesAsVectors() {
        byte[] emf = BuildEmf(EmfRecord(43, 10, 10, 90, 90));  // RECTANGLE

        Assert.True(PdfDocument.TryValidateImageBytes(emf, out OfficeImageInfo? imageInfo, out string? unsupportedReason), unsupportedReason);
        Assert.Null(unsupportedReason);
        Assert.NotNull(imageInfo);
        Assert.Equal(OfficeImageFormat.Svg, imageInfo!.Format);
        Assert.NotEmpty(PdfDocument.Create().Image(emf, 50, 50).ToBytes());
    }

    [Fact]
    public void TryValidateImageBytes_RejectsAMetafileThatImageCannotPlace() {
        byte[] emf = BuildEmf();                                // no drawing records

        Assert.False(PdfDocument.TryValidateImageBytes(emf, out _, out string? unsupportedReason));
        Assert.False(string.IsNullOrEmpty(unsupportedReason));
        Assert.Throws<NotSupportedException>(() => PdfDocument.Create().Image(emf, 50, 50));
    }

    [Fact]
    public void MetafileDrawnInPartIsReportedByTheDocumentThatPlacesIt() {
        byte[] emf = BuildEmf(EmfRecord(43, 10, 10, 90, 90), EmfRecord(73, 10, 10, 90, 90, 0));  // RECTANGLE, INVERTRGN
        var report = new PdfConversionReport();
        var options = new PdfCreateOptions();
        options.ReportDiagnosticsTo(report, "Test");

        Assert.NotEmpty(PdfDocument.Create(options).Image(emf, 50, 50).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        PdfConversionWarning warning = Assert.Single(report.Warnings, item => item.Code == OfficeDiagnosticCodes.ImageSourceSvgPreviewLoss);
        Assert.Contains("INVERTRGN", warning.Message, StringComparison.Ordinal);
        Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
    }

    private static byte[] EmfRecord(int type, params int[] values) {
        var record = new byte[8 + values.Length * 4];
        Write(record, 0, type);
        Write(record, 4, record.Length);
        for (int index = 0; index < values.Length; index++) Write(record, 8 + index * 4, values[index]);
        return record;
    }

    // An EMF on a 100-pixel, 100-millimetre reference device with the given records and an end-of-file record.
    private static byte[] BuildEmf(params byte[][] records) {
        var stream = new MemoryStream();
        var header = new byte[88];
        Write(header, 0, 1);
        Write(header, 4, header.Length);
        Write(header, 16, 100);                                 // bounds
        Write(header, 20, 100);
        Write(header, 32, 10000);                               // frame in 0.01 mm
        Write(header, 36, 10000);
        Write(header, 40, 0x464D4520);
        Write(header, 44, 0x00010000);
        header[56] = 1;                                         // handles
        Write(header, 72, 100);                                 // device pixels
        Write(header, 76, 100);
        Write(header, 80, 100);                                 // device millimetres
        Write(header, 84, 100);
        stream.Write(header, 0, header.Length);
        foreach (byte[] record in records) stream.Write(record, 0, record.Length);
        byte[] eof = EmfRecord(14, 0, 16, 20);
        stream.Write(eof, 0, eof.Length);
        byte[] emf = stream.ToArray();
        Write(emf, 48, emf.Length);
        Write(emf, 52, records.Length + 2);
        return emf;
    }

    private static void Write(byte[] target, int offset, int value) {
        target[offset] = (byte)value;
        target[offset + 1] = (byte)(value >> 8);
        target[offset + 2] = (byte)(value >> 16);
        target[offset + 3] = (byte)(value >> 24);
    }
}
