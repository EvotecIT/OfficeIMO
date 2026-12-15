using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfNativeSaveLossTests {
    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, false)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public async Task WriterLossBlocksEveryAttemptBeforeDestinationWritesAndAllowLossWritesReadableOutput(bool asynchronous, bool fileOutput, bool encrypt) {
        string directory = Path.Combine(Path.GetTempPath(), "officeimo-native-loss-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, "document.pdf");
        byte[] original = [1, 2, 3]; File.WriteAllBytes(path, original);
        using var destination = new MemoryStream(); destination.Write(original, 0, original.Length);
        using PdfDocument document = PdfDocument.Create(builder => builder.Content(content => content.Canvas(canvas =>
            canvas.TextBox("First\nSecond\nThird", global::OfficeIMO.OfficeLength.Points(24D), global::OfficeIMO.OfficeLength.Points(24D), global::OfficeIMO.OfficeLength.Points(120D), global::OfficeIMO.OfficeLength.Points(18D),
                new PdfCanvasTextBoxStyle { FontSize = global::OfficeIMO.OfficeLength.Points(9D), PaddingLeft = global::OfficeIMO.OfficeLength.Points(0D), PaddingRight = global::OfficeIMO.OfficeLength.Points(0D), PaddingTop = global::OfficeIMO.OfficeLength.Points(0D), PaddingBottom = global::OfficeIMO.OfficeLength.Points(0D) }))));
        var options = new PdfSaveOptions { Encryption = encrypt ? PdfStandardEncryptionOptions.ForPermissions("owner-secret", PdfStandardPermissions.Print) : null };
        try {
            for (int attempt = 0; attempt < 2; attempt++) {
                OfficeConversionException error = await Assert.ThrowsAsync<OfficeConversionException>(async () => {
                    if (fileOutput) {
                        if (asynchronous) await document.SaveAsync(path, options);
                        else document.Save(path, options);
                    } else {
                        if (asynchronous) await document.SaveAsync(destination, options);
                        else document.Save(destination, options);
                    }
                });
                Assert.True(Assert.IsType<OfficeConversionReport>(error.Report).HasLoss);
                Assert.Equal(original, File.ReadAllBytes(path)); Assert.Equal(original, destination.ToArray());
            }
            var accepted = new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report, Encryption = options.Encryption };
            if (fileOutput) {
                if (asynchronous) await document.SaveAsync(path, accepted);
                else document.Save(path, accepted);
            } else {
                if (asynchronous) await document.SaveAsync(destination, accepted);
                else document.Save(destination, accepted);
                Assert.Equal(0, destination.Position); Assert.True(destination.CanWrite);
            }
            var readOptions = encrypt ? new PdfLoadOptions { Password = "owner-secret" } : null;
            using PdfDocument reopened = fileOutput ? PdfDocument.Load(path, readOptions) : PdfDocument.Load(new MemoryStream(destination.ToArray()), readOptions);
            Assert.Single(reopened.Pages); Assert.Contains("First", reopened.ExtractText());
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task OpenedPdfStreamSavesReplaceTheContentsAndStopAtTheOutputLimit(bool asynchronous) {
        byte[] source = PdfDocument.Create(compose => compose.Page(page => page.Content(content =>
            content.Item(item => item.Paragraph(text => text.AddText("First")))))).ToBytes();
        using PdfDocument opened = PdfDocument.Load(new MemoryStream(source));

        using var reused = new MemoryStream();
        reused.Write(new byte[source.Length * 4], 0, source.Length * 4);
        if (asynchronous) await opened.SaveAsync(reused); else opened.Save(reused);
        Assert.Equal(0, reused.Position);
        using (PdfDocument reopened = PdfDocument.Load(new MemoryStream(reused.ToArray()))) Assert.Contains("First", reopened.ExtractText());

        using var limited = new MemoryStream();
        var options = new PdfSaveOptions { MaxOutputBytes = 64 };
        if (asynchronous) await Assert.ThrowsAnyAsync<Exception>(() => opened.SaveAsync(limited, options));
        else Assert.ThrowsAny<Exception>(() => opened.Save(limited, options));
        Assert.True(limited.Length <= 64);
    }
}
