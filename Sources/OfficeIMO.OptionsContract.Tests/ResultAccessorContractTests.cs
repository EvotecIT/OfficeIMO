using OfficeIMO.Pdf;
using OfficeIMO.Rtf;
using OfficeIMO.Word;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class ResultAccessorContractTests {
    [Theory]
    [InlineData(typeof(RtfDocumentMergeResult), typeof(RtfDocument), nameof(RtfDocumentMergeResult.Value), null)]
    [InlineData(typeof(PdfBytesResult), typeof(byte[]), nameof(PdfBytesResult.Value), nameof(PdfBytesResult.RequireValue))]
    [InlineData(typeof(WordRepeatingSection), typeof(IReadOnlyList<string>), nameof(WordRepeatingSection.TextItems), null)]
    public void ValuesHaveOneAccessorAndOnlyResultsWithAFailureStateNeedARequireMethod(
        Type owner, Type value, string accessor, string? require) {
        var property = Assert.Single(owner.GetProperties(), p => p.PropertyType == value && p.GetMethod is { IsStatic: false });
        Assert.Equal(accessor, property.Name);
        var readers = owner.GetMethods().Where(m => !m.IsSpecialName && !m.IsStatic &&
            m.ReturnType == value && m.GetParameters().Length == 0);
        if (require == null) Assert.Empty(readers);
        else Assert.Equal(require, Assert.Single(readers).Name);
    }
}
