namespace OfficeIMO.Email.Store.Tests;

public sealed class PstString8CodePageTests {
    [Fact]
    public void String8PropertiesUseTheMessageCodePageOverTheInternetCodePage() {
        // Japanese Outlook stores ANSI subjects in cp932 and often records the MIME body as UTF-8.
        var properties = new[] {
            new MapiProperty(0x3FDE, MapiPropertyType.Integer32, 65001),
            new MapiProperty(0x3FFD, MapiPropertyType.Integer32, 932)
        };
        byte[] subject = { 0x93, 0xFA, 0x96, 0x7B };

        Assert.Equal("日本", PstPropertyContextReader.DecodeString8(subject, PstPropertyContextReader.ResolveCodePage(properties)));
    }
}
