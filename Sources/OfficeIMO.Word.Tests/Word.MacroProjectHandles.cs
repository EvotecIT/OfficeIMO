using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordMacroProjectBytesTests {
    [Fact]
    public void ProjectBytesAreAttachedReplacedAndRemovedWithoutParsing() {
        using var document = WordDocument.Create();
        // Opaque projects are accepted without introducing eager source parsing.
        byte[] original = { 1, 2, 3, 4 };
        document.SetVbaProjectBytes(original);
        Assert.EndsWith("vbaProject.bin", document.InspectVbaProject()!.PartUri);
        Assert.Equal(original, document.GetVbaProjectBytes());
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => document.GetVbaProjectBytes(2));
        using var replacement = new MemoryStream(new byte[] { 5, 6 });
        document.SetVbaProjectBytes(replacement);
        Assert.Equal(new byte[] { 5, 6 }, document.GetVbaProjectBytes());
        Assert.True(document.RemoveVbaProject());
        Assert.False(document.HasVbaProject);
        Assert.Null(document.GetVbaProjectBytes());
    }
}
