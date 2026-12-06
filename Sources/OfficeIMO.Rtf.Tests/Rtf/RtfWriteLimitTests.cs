using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public sealed class RtfWriteLimitTests {
    [Fact]
    public void CharacterLimitStopsOversizedOutputAndAdmitsOutputWithinIt() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph(new string('x', 5000));
        byte[] complete = document.ToBytes();

        Assert.Equal(complete, document.ToBytes(new RtfSaveOptions { MaximumCharacters = complete.Length }, null, CancellationToken.None));
        var error = Assert.Throws<RtfWriteLimitException>(() =>
            document.ToBytes(new RtfSaveOptions { MaximumCharacters = 1000 }, null, CancellationToken.None));
        Assert.Equal(1000, error.Limit);
        Assert.Throws<RtfWriteLimitException>(() => document.ToRtf(new RtfSaveOptions { MaximumCharacters = 1000 }));
        Assert.ThrowsAny<OperationCanceledException>(() => document.ToBytes(null, null, new CancellationToken(true)));
    }
}
