using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfPageImportByteInputLimitsTests {
    [Theory]
    [InlineData("append", false)]
    [InlineData("prepend", false)]
    [InlineData("insert", false)]
    [InlineData("append", true)]
    [InlineData("prepend", true)]
    [InlineData("insert", true)]
    public void AllPagesByteImportsEnforceTheOriginalInputLimit(string placement, bool flatten) {
        byte[] source = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Incoming")).ToBytes();
        byte[] targetBytes = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Original")).ToBytes();
        var target = PdfDocument.Load(targetBytes);
        var options = new PdfPageImportOptions {
            FlattenVisualAnnotations = flatten,
            SourceReadOptions = new PdfLoadOptions { Limits = new PdfReadLimits { MaxInputBytes = source.Length - 1 } }
        };

        var error = Assert.Throws<OfficeLimitExceededException>(() => placement switch {
            "append" => target.Edited(copy => copy.Pages.Append(source, OfficePageSelector.Parse("all"), options)),
            "prepend" => target.Edited(copy => copy.Pages.Prepend(source, importOptions: options)),
            _ => target.Edited(copy => copy.Pages.Insert(1, source, importOptions: options))
        });

        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), error.LimitName);
        Assert.Equal(source.Length - 1, error.Limit);
        Assert.Equal(source.Length, error.Actual);
        Assert.Equal(targetBytes, target.ToBytes());
    }
}
