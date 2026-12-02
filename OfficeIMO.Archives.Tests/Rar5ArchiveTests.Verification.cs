using System.Security.Cryptography;

namespace OfficeIMO.Archives.Tests;

public sealed partial class Rar5ArchiveTests {
    [Fact]
    public void LaterSolidPasswordRejectionPreservesVerifiedMembersAndRequestedOrder() {
        using var fixture = SolidAesFixture("data-crc-solid");
        byte[] bytes = fixture.ToArray();
        byte[] verifier = { 0x40, 0xfe, 0xba, 0x5e, 0x08, 0x8d, 0x89, 0x36, 0x12, 0x1d, 0x9e, 0xad };
        int continuation = Find(bytes, new byte[] { (byte)'b', (byte)'.', (byte)'b', (byte)'i', (byte)'n' });
        int checkOffset = Find(bytes, verifier, continuation);
        // Change only b.bin's verifier and digest so its header still parses and a.bin still verifies.
        verifier[0] ^= 0x80;
        using var sha256 = SHA256.Create();
        byte[] digest = sha256.ComputeHash(verifier, 0, 8);
        Buffer.BlockCopy(digest, 0, verifier, 8, 4);
        ReplaceAndRefreshHeader(bytes, checkOffset, verifier);

        using var source = new MemoryStream(bytes, writable: false);
        using var inspection = ArchiveInspector.Open(source, new ArchiveInspectionOptions { Rar5Password = SolidAesPassword });
        ArchiveVerificationResult result = inspection.Verify(new[] { 1, 0, 2 });

        Assert.Collection(result.Members,
            member => {
                Assert.Equal("b.bin", member.Entry.RawName);
                Assert.Equal(ArchiveVerificationStatus.PasswordRejected, member.Status);
                Assert.Equal("RAR5_PASSWORD_REJECTED", member.Code);
            },
            member => {
                Assert.Equal("a.bin", member.Entry.RawName);
                Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
            },
            member => {
                Assert.Equal("c.bin", member.Entry.RawName);
                Assert.Equal(ArchiveVerificationStatus.Verified, member.Status);
            });
    }
}
