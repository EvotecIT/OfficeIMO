using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfModernEncryptedReadTests {
    private const string Revision5Fixture = "JVBERi0xLjMKJeLjz9MKMSAwIG9iago8PAovUHJvZHVjZXIgPGYzNDBhMDYwODVkMjY2MTk5ZjEwM2ZhMGEyOGQ1YmVjYzcwYjM2NjExZGRjNjkzMTM2MzNhMmNkZTYzMzJlYzM+Ci9UaXRsZSA8YTA5OGFmMTI3NTE3YjIyNTA2ODY5MmFiNjNkNDNkMzc3YjFiYTRiNGM4ZjQ5ZWY1ZjkyMDFhYTIzYzZhZTc1NmNmNGJjNDQyYzA1Y2Y0NDIxNjk2MDE5ZWQ1YzMwM2IyPgo+PgplbmRvYmoKMiAwIG9iago8PAovVHlwZSAvUGFnZXMKL0NvdW50IDEKL0tpZHMgWyA0IDAgUiBdCj4+CmVuZG9iagozIDAgb2JqCjw8Ci9UeXBlIC9DYXRhbG9nCi9QYWdlcyAyIDAgUgo+PgplbmRvYmoKNCAwIG9iago8PAovVHlwZSAvUGFnZQovUmVzb3VyY2VzIDw8Cj4+Ci9NZWRpYUJveCBbIDAuMCAwLjAgMjAwIDIwMCBdCi9QYXJlbnQgMiAwIFIKPj4KZW5kb2JqCjUgMCBvYmoKPDwKL1YgNQovUiA1Ci9MZW5ndGggMjU2Ci9QIDQyOTQ5NjcyOTIKL0ZpbHRlciAvU3RhbmRhcmQKL08gPDY4NmM1YzdiN2VhNzYwMDZjNTEwZDQzMDE2YWY5M2JmMmM1Y2IyNjMyZTdlNTRlODZjYjA4ZDI3NDRjMTU0NzY1OTBkYzhlZmFmYWM5MjY4NzY5ZTEyZmM2ODIzMGFhMj4KL1UgPDZmZmFjMWVjNGZhNGMwZGE3NDM3NzEzZGQ0MDViNjk3MjlmY2U5YTQxNzY2YjkxNTM3YzZlY2JmOGQ1MmM2OGY4MzA3NTg3NmE3OWZiOGE5NjkzZWFlMjhkM2JhZDY1Yz4KL0NGIDw8Ci9TdGRDRiA8PAovQXV0aEV2ZW50IC9Eb2NPcGVuCi9DRk0gL0FFU1YzCi9MZW5ndGggMzIKPj4KPj4KL1N0bUYgL1N0ZENGCi9TdHJGIC9TdGRDRgovT0UgPDdkOGU0ZWIxMWYyYzk3ZTQ1NzZkMDM4ZmQ3OWVkYjJmYWIyYmRjMTM0M2M1NGI3ZDhhZTU3OTUzNThkY2E0YmY+Ci9VRSA8Yjc4YmIyYTE0ZTMxN2RiZjI4NzFjYzRjOWFjYzdmNzAxMDU3ZjFjZTQzNTk3YTFjYzhiZDBkMzNlMTBhYTdlMD4KL1Blcm1zIDw3OTUwNWQ4NjlmOWRkOTA2N2I5MzVmZTQwMTJmMGNhYz4KPj4KZW5kb2JqCnhyZWYKMCA2CjAwMDAwMDAwMDAgNjU1MzUgZiAKMDAwMDAwMDAxNSAwMDAwMCBuIAowMDAwMDAwMjE5IDAwMDAwIG4gCjAwMDAwMDAyNzggMDAwMDAgbiAKMDAwMDAwMDMyNyAwMDAwMCBuIAowMDAwMDAwNDIxIDAwMDAwIG4gCnRyYWlsZXIKPDwKL1NpemUgNgovUm9vdCAzIDAgUgovSW5mbyAxIDAgUgovSUQgWyA8NjUzNjMwMzgzNDMyNjE2MzYxMzUzNDY1MzAzNTMxNjM2NjYyNjE2MzMwMzY2NjYzMzk2MTM0MzIzODM0NjYzOT4gPDY1MzYzMDM4MzQzMjYxNjM2MTM1MzQ2NTMwMzUzMTYzNjY2MjYxNjMzMDM2NjY2MzM5NjEzNDMyMzgzNDY2Mzk+IF0KL0VuY3J5cHQgNSAwIFIKPj4Kc3RhcnR4cmVmCjk3NgolJUVPRgo=";
    private const string Revision6Fixture = "JVBERi0xLjMKJeLjz9MKMSAwIG9iago8PAovUHJvZHVjZXIgPDVlYWRkZGMxZDc5NjRhYmY5NDljYjViMmUxMTc3MjNhZWUyNTAwNjFlZjI2NzMyYzQyYWQ1YmZhZmZhMWM0YzQ+Ci9UaXRsZSA8ZTgxOThiNzIxYTY4N2ZhNmRmYjRhMWMyZTRmYWQwZTU5MjZmMzZmYjc0NDc5YzU5ZDU3M2RkNzJkMDE3ZGRiYmViYTExYTA4NGJiOGM4OTRkZDQwZmM4YjM5ZjA4NTc1Pgo+PgplbmRvYmoKMiAwIG9iago8PAovVHlwZSAvUGFnZXMKL0NvdW50IDEKL0tpZHMgWyA0IDAgUiBdCj4+CmVuZG9iagozIDAgb2JqCjw8Ci9UeXBlIC9DYXRhbG9nCi9QYWdlcyAyIDAgUgo+PgplbmRvYmoKNCAwIG9iago8PAovVHlwZSAvUGFnZQovUmVzb3VyY2VzIDw8Cj4+Ci9NZWRpYUJveCBbIDAuMCAwLjAgMjAwIDIwMCBdCi9QYXJlbnQgMiAwIFIKPj4KZW5kb2JqCjUgMCBvYmoKPDwKL1YgNQovUiA2Ci9MZW5ndGggMjU2Ci9QIDQyOTQ5NjcyOTIKL0ZpbHRlciAvU3RhbmRhcmQKL08gPGU0ZWEwMzk5YjUyMjNiYzhkNjI4NTljODA3ODNlMmYxMjg5MWQ4MTNjNTZmYWNmZDZhZjRmN2Q0YWVkYzlkZGM0Nzc0MTk0M2RmYTA1MTYxYjZmM2M3OWRlMjhkOTQyMj4KL1UgPDZlNjgyNGY3YjM3NWExN2MwNGIxMDY3MTA0ZWNkYzE4NjU4ZTlmYjNjNWVkM2JiNjhlZDZlZjBmNWRmNDNkN2E5YWU3OGRhZmE3ZjY3MTFlMjBhOTJiMjM2MDk1MTgzNj4KL0NGIDw8Ci9TdGRDRiA8PAovQXV0aEV2ZW50IC9Eb2NPcGVuCi9DRk0gL0FFU1YzCi9MZW5ndGggMzIKPj4KPj4KL1N0bUYgL1N0ZENGCi9TdHJGIC9TdGRDRgovT0UgPDkyN2U2ZjJiODVmZWFhYjU5MWNjMmExOTU4Y2VmNzdjZWQwMzczMGYwN2U4ZWEzMGM2N2ZjMDVkZmEyMWEzYTA+Ci9VRSA8MGFiZjk5MTI1YzE4YjRhNjEyYmU0MmY1YmJjNjlmOWMzMjAxY2I2ODg3MTRiM2M5M2RlYTRjNWRjMmFjMTRkZj4KL1Blcm1zIDw2MjViMzRkYWI4NzVjOWZiNTc2ZDE1MmE0YmUxOTk2NT4KPj4KZW5kb2JqCnhyZWYKMCA2CjAwMDAwMDAwMDAgNjU1MzUgZiAKMDAwMDAwMDAxNSAwMDAwMCBuIAowMDAwMDAwMjE5IDAwMDAwIG4gCjAwMDAwMDAyNzggMDAwMDAgbiAKMDAwMDAwMDMyNyAwMDAwMCBuIAowMDAwMDAwNDIxIDAwMDAwIG4gCnRyYWlsZXIKPDwKL1NpemUgNgovUm9vdCAzIDAgUgovSW5mbyAxIDAgUgovSUQgWyA8MzU2NDMwMzk2MjYyMzE2MjM5NjEzMTM0MzQzODY0Mzk2NDY2MzgzODM3NjQzNTM5MzEzODY1MzMzMDYzMzk2Nj4gPDM1NjQzMDM5NjI2MjMxNjIzOTYxMzEzNDM0Mzg2NDM5NjQ2NjM4MzgzNzY0MzUzOTMxMzg2NTMzMzA2MzM5NjY+IF0KL0VuY3J5cHQgNSAwIFIKPj4Kc3RhcnR4cmVmCjk3NgolJUVPRgo=";

    [Theory]
    [InlineData(Revision5Fixture)]
    [InlineData(Revision6Fixture)]
    public void ModernPasswordNormalizationRejectsOversizedCallerInput(string fixture) {
        byte[] pdf = Convert.FromBase64String(fixture);

        Assert.Throws<ArgumentOutOfRangeException>(() =>
            PdfInspector.Inspect(pdf, new PdfLoadOptions { Password = new string('a', 4097) }));
    }

    [Theory]
    [InlineData(Revision5Fixture, 5, "External R5 Fixture")]
    [InlineData(Revision6Fixture, 6, "External R6 Fixture")]
    public void ExternalAes256FixturesReadWithUserAndOwnerPasswords(string fixture, int revision, string title) {
        byte[] pdf = Convert.FromBase64String(fixture);

        PdfDocumentInfo userInfo = PdfInspector.Inspect(pdf, new PdfLoadOptions { Password = "open" });
        PdfDocumentInfo ownerInfo = PdfInspector.Inspect(pdf, new PdfLoadOptions { Password = "owner" });

        Assert.Equal(revision, userInfo.Security.EncryptionRevision);
        Assert.Equal(256, userInfo.Security.EncryptionLengthBits);
        Assert.Equal(-4, userInfo.Security.EncryptionPermissions);
        Assert.Equal(PdfStandardPermissions.All, userInfo.Security.AllowedStandardPermissions);
        Assert.Equal(title, userInfo.Properties.Title);
        Assert.Equal(title, ownerInfo.Properties.Title);
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => PdfInspector.Inspect(pdf, new PdfLoadOptions { Password = "wrong" })).Reason);
    }

    [Fact]
    public void Revision6EntriesPaddedBeyond48BytesOpenWithUserAndOwnerPasswords() {
        // Acrobat X/XI pad /O and /U to 127 bytes; only the first 48 carry the hash and salts.
        string text = System.Text.Encoding.ASCII.GetString(Convert.FromBase64String(Revision6Fixture));
        string padding = new string('0', 2 * (127 - 48));
        text = System.Text.RegularExpressions.Regex.Replace(text, @"/([OU]) <([0-9a-f]{96})>", match => "/" + match.Groups[1].Value + " <" + match.Groups[2].Value + padding + ">");
        int xref = text.IndexOf("\nxref\n", StringComparison.Ordinal) + 1;
        text = System.Text.RegularExpressions.Regex.Replace(text, @"startxref\n\d+", "startxref\n" + xref);
        byte[] pdf = System.Text.Encoding.ASCII.GetBytes(text);

        Assert.Equal("External R6 Fixture", PdfInspector.Inspect(pdf, new PdfLoadOptions { Password = "open" }).Properties.Title);
        Assert.Equal("External R6 Fixture", PdfInspector.Inspect(pdf, new PdfLoadOptions { Password = "owner" }).Properties.Title);
    }
}
