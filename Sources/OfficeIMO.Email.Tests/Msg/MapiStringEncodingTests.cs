using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class MapiStringEncodingTests {
    static MapiStringEncodingTests() {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    [Fact]
    public void ResolvesDbcsInternetCodePageForString8Content() {
        byte[] propertyStream = BuildPropertyStream(0x3FDE, 932);
        MapiStringEncodingContext context = MapiStringEncodingContext.Resolve(propertyStream, 32, null);
        byte[] bytes = Encoding.GetEncoding(932).GetBytes("日本語の添付.msg");
        var diagnostics = new List<EmailDiagnostic>();

        string decoded = context.Decode(bytes, diagnostics, "subject");

        Assert.Equal(932, context.PrimaryCodePage);
        Assert.Equal("日本語の添付.msg", decoded);
        Assert.Empty(diagnostics);
    }

    [Fact]
    public void RejectsUtf16AsString8CodePageAndUsesLocaleAnsiPage() {
        byte[] propertyStream = new byte[64];
        WriteProperty(propertyStream, 32, 0x3FFD, 1200);
        WriteProperty(propertyStream, 48, 0x3FF1, 1045); // pl-PL -> Windows-1250
        MapiStringEncodingContext context = MapiStringEncodingContext.Resolve(propertyStream, 32, null);
        byte[] bytes = Encoding.GetEncoding(1250).GetBytes("Zażółć gęślą");

        string decoded = context.Decode(bytes, new List<EmailDiagnostic>(), "body");

        Assert.Equal(1250, context.PrimaryCodePage);
        Assert.Equal("Zażółć gęślą", decoded);
    }

    [Theory]
    // The strings are in the code page of the message; the other one describes the HTML.
    [InlineData(65001, 1252, "63616680", "caf\u20ac")]
    [InlineData(28591, 1252, "9361949F", "\u201ca\u201d\u0178")]
    // Text in code page 1252 that is valid UTF-8 as well.
    [InlineData(65001, 1252, "C3A9", "\u00c3\u00a9")]
    [InlineData(1252, 65001, "C3A9", "\u00e9")]
    [InlineData(65001, 932, "93FA967B", "\u65e5\u672c")]
    // The other code page helps when the one of the message is missing or does not fit.
    [InlineData(65001, 0, "C3A9", "\u00e9")]
    [InlineData(1252, 65001, "E9", "\u00e9")]
    public void EightBitStringsUseTheMessageCodePageFirst(int internetCodePage, int messageCodePage, string bytes, string expected) {
        byte[] propertyStream = new byte[64];
        WriteProperty(propertyStream, 32, 0x3FDE, internetCodePage);
        if (messageCodePage != 0) WriteProperty(propertyStream, 48, 0x3FFD, messageCodePage);
        byte[] content = Enumerable.Range(0, bytes.Length / 2).Select(index => Convert.ToByte(bytes.Substring(index * 2, 2), 16)).ToArray();

        Assert.Equal(expected, MapiStringEncodingContext.Resolve(propertyStream, 32, null).Decode(content, new List<EmailDiagnostic>(), "subject"));
    }

    private static byte[] BuildPropertyStream(ushort propertyId, int value) {
        byte[] stream = new byte[48];
        WriteProperty(stream, 32, propertyId, value);
        return stream;
    }

    private static void WriteProperty(byte[] stream, int offset, ushort propertyId, int value) {
        EmailBinary.WriteUInt32(stream, offset, ((uint)propertyId << 16) | (ushort)MapiPropertyType.Integer32);
        EmailBinary.WriteUInt32(stream, offset + 8, unchecked((uint)value));
    }
}
