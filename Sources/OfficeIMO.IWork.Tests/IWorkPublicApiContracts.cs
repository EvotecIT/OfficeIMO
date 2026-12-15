using System.Reflection;
using OfficeIMO.Excel.IWork;
using OfficeIMO.PowerPoint.IWork;
using OfficeIMO.Word.IWork;

namespace OfficeIMO.IWork.Tests;

public sealed class IWorkPublicApiContracts {
    [Fact]
    public void ConversionReportsAndResultsUseTheSharedLossContract() {
        Assert.True(typeof(OfficeConversionReport).IsAssignableFrom(typeof(IWorkConversionReport)));

        Assert.Equal(typeof(Task<OfficeConversionResult<OfficeIMO.Word.WordDocument>>),
            typeof(WordIWorkConverter).GetMethod(nameof(WordIWorkConverter.ToWordAsync))!.ReturnType);
        Assert.Equal(typeof(Task<OfficeConversionResult<OfficeIMO.Excel.ExcelDocument>>),
            typeof(ExcelIWorkConverter).GetMethod(nameof(ExcelIWorkConverter.ToExcelAsync))!.ReturnType);
        Assert.Equal(typeof(Task<OfficeConversionResult<OfficeIMO.PowerPoint.PowerPointDocument>>),
            typeof(PowerPointIWorkConverter).GetMethod(nameof(PowerPointIWorkConverter.ToPowerPointAsync))!.ReturnType);
    }

    [Fact]
    public void SourceReadingAndDestinationConversionRemainSeparate() {
        Assert.Null(typeof(IWorkLoadOptions).GetProperty("ImportMode"));
        Assert.NotNull(typeof(IWorkConversionOptions).GetProperty("Mode"));

        AssertSourceExtension(typeof(WordIWorkConverter), "ToWord", typeof(OfficeIMO.Word.WordDocument));
        AssertSourceExtension(typeof(ExcelIWorkConverter), "ToExcel", typeof(OfficeIMO.Excel.ExcelDocument));
        AssertSourceExtension(typeof(PowerPointIWorkConverter), "ToPowerPoint", typeof(OfficeIMO.PowerPoint.PowerPointDocument));

        MethodInfo[] converterMethods = new[] {
                typeof(WordIWorkConverter),
                typeof(ExcelIWorkConverter),
                typeof(PowerPointIWorkConverter)
            }
            .SelectMany(static type => type.GetMethods(BindingFlags.Public | BindingFlags.Static))
            .ToArray();
        Assert.DoesNotContain(converterMethods, static method =>
            method.Name.StartsWith("Load", StringComparison.Ordinal)
            || method.Name.EndsWith("Result", StringComparison.Ordinal));
    }

    [Fact]
    public void LoadSupportsDetectedStreamsAndByteArrays() {
        MethodInfo[] methods = typeof(IWorkSourceDocument).GetMethods(
            BindingFlags.Public | BindingFlags.Static);

        Assert.Contains(methods, static method => HasLeadingParameters(method, typeof(Stream), typeof(IWorkLoadOptions)));
        Assert.Contains(methods, static method => HasLeadingParameters(method, typeof(byte[]), typeof(IWorkLoadOptions)));
    }

    [Fact]
    public void DiscardedPreReleaseNamesAreNotExported() {
        AssertTypesAreNotExported(typeof(IWorkSourceDocument).Assembly,
            "IWorkImportMode", "IWorkImportReport");
        AssertTypesAreNotExported(typeof(WordIWorkConverter).Assembly,
            "IWorkPagesLoadResult", "PagesToWordResult");
        AssertTypesAreNotExported(typeof(ExcelIWorkConverter).Assembly,
            "IWorkNumbersLoadResult", "NumbersToExcelResult");
        AssertTypesAreNotExported(typeof(PowerPointIWorkConverter).Assembly,
            "IWorkKeynoteLoadResult", "KeynoteToPowerPointResult");
    }

    private static void AssertSourceExtension(Type converterType, string methodName, Type resultType) {
        MethodInfo method = Assert.Single(
            converterType.GetMethods(BindingFlags.Public | BindingFlags.Static),
            candidate => candidate.Name == methodName);
        Assert.Equal(resultType, method.ReturnType);
        Assert.Equal(typeof(IWorkSourceDocument), method.GetParameters()[0].ParameterType);
        Assert.NotNull(method.GetCustomAttribute<System.Runtime.CompilerServices.ExtensionAttribute>());
    }

    private static void AssertTypesAreNotExported(Assembly assembly, params string[] names) {
        Type[] exportedTypes = assembly.GetExportedTypes();
        foreach (string name in names) {
            Assert.DoesNotContain(exportedTypes, type => type.Name == name);
        }
    }

    private static bool HasLeadingParameters(MethodInfo method, params Type[] expected) {
        if (method.Name != nameof(IWorkSourceDocument.Load)) return false;
        ParameterInfo[] parameters = method.GetParameters();
        return parameters.Length >= expected.Length
            && expected.Select((type, index) => parameters[index].ParameterType == type).All(static match => match);
    }
}
