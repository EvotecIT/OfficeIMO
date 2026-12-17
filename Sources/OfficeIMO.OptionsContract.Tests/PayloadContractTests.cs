using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class PayloadContractTests {
    [Theory]
    [InlineData(typeof(WordDocument))]
    [InlineData(typeof(ExcelDocument))]
    [InlineData(typeof(PowerPointDocument))]
    [InlineData(typeof(Rtf.RtfDocument))]
    [InlineData(typeof(OpenDocument.OdfDocument))]
    public void InventoryUsesOneOptionsAndCancellationContract(Type document) {
        var inventory = Assert.Single(document.GetMethods(), method => method.Name == "GetEmbeddedPayloads");
        Assert.Equal(typeof(IReadOnlyList<OfficeEmbeddedPayloadInfo>), inventory.ReturnType);
        var parameters = inventory.GetParameters();
        Assert.Equal(new[] { typeof(OfficeEmbeddedPayloadInspectionOptions), typeof(CancellationToken) },
            parameters.Select(parameter => parameter.ParameterType));
        Assert.Equal(new[] { "options", "cancellationToken" }, parameters.Select(parameter => parameter.Name));
        Assert.All(parameters, parameter => Assert.True(parameter.IsOptional));
        Assert.Null(parameters[0].DefaultValue);

        var open = Assert.Single(document.GetMethods(), method => method.Name == "OpenEmbeddedPayload");
        Assert.Equal(typeof(Stream), open.ReturnType);
        Assert.Equal(new[] { typeof(string), typeof(long), typeof(CancellationToken) },
            open.GetParameters().Select(parameter => parameter.ParameterType));
    }

    [Theory]
    [InlineData(typeof(WordDocument))]
    [InlineData(typeof(ExcelDocument))]
    [InlineData(typeof(PowerPointDocument))]
    public void VbaReadsHaveOneBoundedDefault(Type document) {
        var inspect = Assert.Single(document.GetMethods(), method => method.Name == "InspectVbaProject");
        var read = Assert.Single(document.GetMethods(), method => method.Name == "GetVbaProjectBytes");
        Assert.Equal(typeof(OfficeVbaProjectInfo), inspect.ReturnType);
        Assert.Equal(typeof(byte[]), read.ReturnType);
        Assert.Equal(new[] { typeof(bool), typeof(long) }, inspect.GetParameters().Select(parameter => parameter.ParameterType));
        var hash = inspect.GetParameters()[0];
        Assert.Equal("includeSha256", hash.Name);
        Assert.False(Assert.IsType<bool>(hash.DefaultValue));
        foreach (var limit in new[] { inspect.GetParameters()[1], Assert.Single(read.GetParameters()) }) {
            Assert.Equal("maxBytes", limit.Name);
            Assert.Equal(typeof(long), limit.ParameterType);
            Assert.Equal(OfficeVbaProjectInfo.DefaultMaxProjectBytes, limit.DefaultValue);
        }
    }

    [Fact]
    public void EmptyPackagesReportAbsenceAndHonorCancellationAndExplicitLimits() {
        using var word = WordDocument.Create();
        using var excel = ExcelDocument.Create();
        using var slides = PowerPointDocument.Create();
        Check(word.HasVbaProject, word.InspectVbaProject, word.GetVbaProjectBytes, word.RemoveVbaProject, word.GetEmbeddedPayloads);
        Check(excel.HasVbaProject, excel.InspectVbaProject, excel.GetVbaProjectBytes, excel.RemoveVbaProject, excel.GetEmbeddedPayloads);
        Check(slides.HasVbaProject, slides.InspectVbaProject, slides.GetVbaProjectBytes, slides.RemoveVbaProject, slides.GetEmbeddedPayloads);

        static void Check(bool hasProject, Func<bool, long, OfficeVbaProjectInfo?> inspect, Func<long, byte[]?> read,
            Func<bool> remove, Func<OfficeEmbeddedPayloadInspectionOptions?, CancellationToken, IReadOnlyList<OfficeEmbeddedPayloadInfo>> inventory) {
            Assert.False(hasProject);
            Assert.Null(inspect(false, 1));
            Assert.Null(read(1));
            Assert.False(remove());
            Assert.Throws<ArgumentOutOfRangeException>(() => inspect(false, 0));
            Assert.Throws<ArgumentOutOfRangeException>(() => read(0));
            Assert.ThrowsAny<OperationCanceledException>(() => inventory(null, new CancellationToken(canceled: true)));
        }
    }
}
