using OfficeIMO.PowerPoint;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class SlideExportContractTests {
    [Theory]
    [InlineData("ExportSlide", typeof(OfficeConversionReport))]
    [InlineData("ExportSlideAsync", typeof(Task<OfficeConversionReport>))]
    public void SlideExportFollowsTheSaveContract(string name, Type result) {
        var methods = typeof(PowerPointDocument).GetMethods().Where(m => m.Name == name).ToArray();
        Assert.Equal(2, methods.Length);
        foreach (Type destination in new[] { typeof(string), typeof(Stream) }) {
            var method = Assert.Single(methods, m => m.GetParameters() is [_, var output, _, _] && output.ParameterType == destination);
            Assert.Equal(result, method.ReturnType);
            var parameters = method.GetParameters();
            Assert.Equal(new[] { "slideIndex", destination == typeof(string) ? "path" : "stream", "options", "cancellationToken" },
                parameters.Select(p => p.Name));
            Assert.Equal(new[] { typeof(int), destination, typeof(PowerPointSaveOptions), typeof(CancellationToken) },
                parameters.Select(p => p.ParameterType));
            Assert.All(parameters.Skip(2), p => Assert.True(p.IsOptional));
        }
    }
}
