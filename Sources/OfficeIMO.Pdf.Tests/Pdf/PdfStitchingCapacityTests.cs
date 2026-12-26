using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed partial class PdfColorFunctionTests {
    [Theory]
    [InlineData(64, true)]
    [InlineData(8191, true)]
    [InlineData(8192, false)]
    public void Type3SupportsExpandedGradientsWithinBoundedFunctionCount(int count, bool supported) {
        var children = new PdfArray();
        for (int i = 0; i < count; i++) children.Items.Add(Type2(new[] { 0D }, new[] { 1D }));
        var functionObject = Dictionary(
            ("FunctionType", Number(3)), ("Domain", Numbers(0D, 1D)),
            ("Functions", children),
            ("Bounds", Numbers(Enumerable.Range(1, count - 1).Select(i => (double)i / count).ToArray())),
            ("Encode", Numbers(Enumerable.Range(0, count * 2).Select(i => (double)(i % 2)).ToArray())));
        bool resolved = PdfColorSpaceFunctionResolver.TryCreateFunction(functionObject, 1, 1,
            new Dictionary<int, PdfIndirectObject>(), 256 * 1024, out PdfColorFunction function);
        Assert.Equal(supported, resolved);
        if (!supported) return;
        var result = new double[1];
        Assert.True(function.TryEvaluate(new[] { 12.25 / count }, result));
        Assert.Equal(.25, result[0], 8);
    }

    [Fact]
    public void ManyStitchingFunctionsSharingLargeArraysStayWithinTheByteLimit() {
        const int count = 2000, parents = 100;
        PdfObject leaf = Type2(new[] { 0D }, new[] { 1D });
        PdfArray leaves = new PdfArray(), functions = new PdfArray();
        for (int i = 0; i < count; i++) leaves.Items.Add(leaf);
        PdfArray bounds = Numbers(Enumerable.Range(1, count - 1).Select(i => (double)i / count).ToArray());
        PdfArray encode = Numbers(new double[count * 2]);
        for (int i = 0; i < parents; i++) {
            functions.Items.Add(Dictionary(("FunctionType", Number(3)), ("Domain", Numbers(0D, 1D)),
                ("Functions", leaves), ("Bounds", bounds), ("Encode", encode)));
        }
        PdfDictionary root = Dictionary(("FunctionType", Number(3)), ("Domain", Numbers(0D, 1D)), ("Functions", functions),
            ("Bounds", Numbers(Enumerable.Range(1, parents - 1).Select(i => (double)i / parents).ToArray())),
            ("Encode", Numbers(new double[parents * 2])));
        Assert.Throws<OfficeLimitExceededException>(() => PdfColorSpaceFunctionResolver.TryCreateFunction(root, 1, 1,
            new Dictionary<int, PdfIndirectObject>(), 256 * 1024, out _));
    }

    [Fact]
    public void NestedStitchingWithMillionsOfSharedPartsIsNotAcceptedAsAShading() {
        const int count = 2000;
        PdfDictionary Stitch(PdfObject child) {
            var children = new PdfArray();
            for (int i = 0; i < count; i++) children.Items.Add(child);
            return Dictionary(
                ("FunctionType", Number(3)), ("Domain", Numbers(0D, 1D)), ("Functions", children),
                ("Bounds", Numbers(Enumerable.Range(1, count - 1).Select(i => (double)i / count).ToArray())),
                ("Encode", Numbers(Enumerable.Range(0, count * 2).Select(i => (double)(i % 2)).ToArray())));
        }
        Assert.True(Resolve(Stitch(Type2(new[] { 0D }, new[] { 1D }))));
        Assert.False(Resolve(Stitch(Stitch(Type2(new[] { 0D }, new[] { 1D })))));

        static bool Resolve(PdfObject function) => PdfColorSpaceFunctionResolver.TryCreateShadingFunction(function, 1,
            new Dictionary<int, PdfIndirectObject>(), 256 * 1024, null, out _);
    }
}
