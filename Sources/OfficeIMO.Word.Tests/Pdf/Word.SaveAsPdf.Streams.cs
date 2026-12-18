using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void Test_WordDocument_SaveAsPdf_ToStream_NotWritable_Throws() {
        var docPath = Path.Combine(_directoryWithFiles, "PdfStreamReadOnly.docx");

        using var document = WordDocument.Create(docPath);
        document.AddParagraph("Hello World");
        document.Save();

        using var stream = new MemoryStream(new byte[1], 0, 1, writable: false);
        Assert.Throws<ArgumentException>(() => document.SaveAsPdf(stream));
    }

    [Fact]
    public async Task Test_WordDocument_SaveAsPdfAsync_ToStream_NotWritable_Throws() {
        var docPath = Path.Combine(_directoryWithFiles, "PdfStreamReadOnlyAsync.docx");

        using var document = WordDocument.Create(docPath);
        document.AddParagraph("Hello World");
        document.Save();

        using var stream = new MemoryStream(new byte[1], 0, 1, writable: false);
        await Assert.ThrowsAsync<ArgumentException>(() => document.SaveAsPdfAsync(stream, cancellationToken: CancellationToken.None));
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_ToStream_Rewinds() {
        var docPath = Path.Combine(_directoryWithFiles, "PdfStreamRewind.docx");

        using var document = WordDocument.Create(docPath);
        document.AddParagraph("Hello World");
        document.Save();

        using var stream = new MemoryStream();
        document.SaveAsPdf(stream);
        Assert.Equal(0, stream.Position);
        Assert.True(stream.Length > 0);
    }

    [Fact]
    public async Task Test_WordDocument_SaveAsPdfAsync_ToStream_Rewinds() {
        var docPath = Path.Combine(_directoryWithFiles, "PdfStreamRewindAsync.docx");

        using var document = WordDocument.Create(docPath);
        document.AddParagraph("Hello World");
        document.Save();

        using var stream = new MemoryStream();
        await document.SaveAsPdfAsync(stream, cancellationToken: CancellationToken.None);
        Assert.Equal(0, stream.Position);
        Assert.True(stream.Length > 0);
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_OfficeIMOEngine_ToStream_Rewinds() {
        var docPath = Path.Combine(_directoryWithFiles, "PdfNativeStreamRewind.docx");

        using var document = WordDocument.Create(docPath);
        document.AddParagraph("Hello native stream");
        document.Save();

        using var stream = new MemoryStream();
        document.SaveAsPdf(stream, new WordPdfExportOptions());
        Assert.Equal(0, stream.Position);
        Assert.True(stream.Length > 0);
    }

    [Fact]
    public async Task Test_WordDocument_SaveAsPdfAsync_OfficeIMOEngine_ToStream_Rewinds() {
        var docPath = Path.Combine(_directoryWithFiles, "PdfNativeStreamRewindAsync.docx");

        using var document = WordDocument.Create(docPath);
        document.AddParagraph("Hello native async stream");
        document.Save();

        using var stream = new MemoryStream();
        await document.SaveAsPdfAsync(stream, new WordPdfExportOptions(), CancellationToken.None);
        Assert.Equal(0, stream.Position);
        Assert.True(stream.Length > 0);
    }

    [Fact]
    public void Test_WordDocument_ToPdf_OfficeIMOEngine_ToBytes_UsesNativeEngine() {
        var docPath = Path.Combine(_directoryWithFiles, "PdfNativeAsyncBytes.docx");

        using var document = WordDocument.Create(docPath);
        document.AddParagraph("Hello native async bytes");
        document.Save();

        byte[] bytes = document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(240),OfficeIMO.OfficeLength.Points(320)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(36))
        }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.True(bytes.Length > 0);
        PdfCore.PdfPageInfo pageInfo = Assert.Single(PdfCore.PdfInspector.Inspect(bytes).Pages);
        Assert.Equal(240, pageInfo.Width, 1);
        Assert.Equal(320, pageInfo.Height, 1);

        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Contains("Hello native async bytes", pdf.GetPage(1).Text);
    }

    [Fact]
    public void Test_WordDocument_SaveAsPdf_LoadedFixtureWithoutSettingsPart_ToBytes_UsesNativeEngine() {
        string docPath = GetFixtureDoc("BasicDocument.docx");

        using WordDocument document = WordDocument.Load(docPath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly });

        byte[] bytes = document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        Assert.True(bytes.Length > 4);
        Assert.Equal((byte)'%', bytes[0]);
        Assert.Equal((byte)'P', bytes[1]);
        Assert.Equal((byte)'D', bytes[2]);
        Assert.Equal((byte)'F', bytes[3]);
    }
}
