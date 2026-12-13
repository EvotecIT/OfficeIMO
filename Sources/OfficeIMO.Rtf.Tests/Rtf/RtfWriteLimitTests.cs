using OfficeIMO.Rtf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

public sealed class RtfWriteLimitTests {
    [Fact]
    public void CharacterLimitStopsOversizedOutputAndAdmitsOutputWithinIt() {
        RtfDocument document = RtfDocument.Create();
        document.AddParagraph(new string('x', 5000));
        byte[] complete = document.ToBytes();

        Assert.Equal(complete, document.ToBytes(new RtfSaveOptions { MaxCharacters = complete.Length }, CancellationToken.None));
        var error = Assert.Throws<OfficeLimitExceededException>(() =>
            document.ToBytes(new RtfSaveOptions { MaxCharacters = 1000 }, CancellationToken.None));
        Assert.Equal(1000, error.Limit);
        Assert.Throws<OfficeLimitExceededException>(() => document.ToRtf(new RtfSaveOptions { MaxCharacters = 1000 }));
        Assert.ThrowsAny<OperationCanceledException>(() => document.ToBytes(null, new CancellationToken(true)));
    }
}
