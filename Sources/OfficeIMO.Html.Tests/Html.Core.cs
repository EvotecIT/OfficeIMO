using OfficeIMO.Html;
using OfficeIMO.Html.Dom;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlCoreTests {
    [Fact]
    public void HtmlConversionDocument_LoadDetectsMetaCharsetFromByteInput() {
        byte[] prefix = Encoding.ASCII.GetBytes("<meta charset='windows-1252'><p>caf");
        byte[] suffix = Encoding.ASCII.GetBytes("</p>");
        using var stream = new MemoryStream(prefix.Concat(new byte[] { 0xE9 }).Concat(suffix).ToArray());

        HtmlSemanticBlock paragraph = Assert.Single(HtmlConversionDocument.Load(stream)
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));

        Assert.Equal("café", paragraph.Text);
    }

    [Fact]
    public void HtmlConversionDocument_LoadDetectsMetaCharsetFromNonSeekableInput() {
        byte[] html = BuildWindows1252Html();
        using var stream = new NonSeekableInputStream(html);

        HtmlSemanticBlock paragraph = Assert.Single(HtmlConversionDocument.Load(stream)
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));

        Assert.Equal("café", paragraph.Text);
    }

    [Fact]
    public async Task HtmlConversionDocument_LoadAsyncDetectsMetaCharsetFromNonSeekableInput() {
        byte[] html = BuildWindows1252Html();
        using var stream = new NonSeekableInputStream(html);

        HtmlSemanticBlock paragraph = Assert.Single((await HtmlConversionDocument.LoadAsync(stream))
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));

        Assert.Equal("café", paragraph.Text);
    }

    [Fact]
    public void HtmlConversionDocument_LoadIgnoresUnsupportedMetaCharset() {
        byte[] html = Encoding.UTF8.GetBytes("<meta charset='not-a-real-encoding'><p>café</p>");
        using var stream = new MemoryStream(html);

        HtmlSemanticBlock paragraph = Assert.Single(HtmlConversionDocument.Load(stream)
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));

        Assert.Equal("café", paragraph.Text);
    }

    [Fact]
    public void HtmlConversionDocument_PrescanIgnoresCommentsAndUsesFirstRealDeclaration() {
        byte[] html = Encoding.UTF8.GetBytes(
            "<!-- <meta charset='windows-1252'> --><meta charset='utf-8'><p>€</p>");
        using var stream = new MemoryStream(html);

        HtmlSemanticBlock paragraph = Assert.Single(HtmlConversionDocument.Load(stream)
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));

        Assert.Equal("€", paragraph.Text);
    }

    [Fact]
    public void HtmlConversionDocument_PrescanUsesHtmlEncodingLabelAliases() {
        byte[] prefix = Encoding.ASCII.GetBytes("<meta charset='iso-8859-1'><p>");
        byte[] html = prefix.Concat(new byte[] { 0x80 }).Concat(Encoding.ASCII.GetBytes("</p>")).ToArray();
        using var stream = new MemoryStream(html);

        HtmlSemanticBlock paragraph = Assert.Single(HtmlConversionDocument.Load(stream)
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));

        Assert.Equal("€", paragraph.Text);
    }

    [Fact]
    public void HtmlConversionDocument_MetaDeclaredUtf16FallsBackToUtf8WithoutBom() {
        byte[] html = Encoding.UTF8.GetBytes("<meta charset='utf-16'><p>€</p>");
        using var stream = new MemoryStream(html);

        HtmlSemanticBlock paragraph = Assert.Single(HtmlConversionDocument.Load(stream)
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));

        Assert.Equal("€", paragraph.Text);
    }

    [Fact]
    public void HtmlConversionDocument_PrescanDetectsBomlessUtf16XmlSignature() {
        byte[] html = new UnicodeEncoding(false, false, true)
            .GetBytes("<?xml version='1.0'?><p>café</p>");
        using var stream = new MemoryStream(html);

        HtmlSemanticBlock paragraph = Assert.Single(HtmlConversionDocument.Load(stream)
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));

        Assert.Equal("café", paragraph.Text);
    }

    [Fact]
    public async Task HtmlConversionDocument_IgnoresXmlDeclarationEncoding() {
        byte[] html = Encoding.UTF8.GetBytes(
            "<?xml version='1.0' encoding='windows-1252'?><p>€</p>");

        using var syncStream = new MemoryStream(html);
        HtmlSemanticBlock syncParagraph = Assert.Single(HtmlConversionDocument.Load(syncStream)
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));
        Assert.Equal("€", syncParagraph.Text);

        using var asyncStream = new MemoryStream(html);
        HtmlSemanticBlock asyncParagraph = Assert.Single((await HtmlConversionDocument.LoadAsync(asyncStream))
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));
        Assert.Equal("€", asyncParagraph.Text);
    }

    [Fact]
    public async Task HtmlConversionDocument_MalformedBomDeclaredHtmlUsesReplacementCharacters() {
        byte[] utf8 = new byte[] { 0xEF, 0xBB, 0xBF }
            .Concat(Encoding.ASCII.GetBytes("<p>A"))
            .Concat(new byte[] { 0xFF })
            .Concat(Encoding.ASCII.GetBytes("B</p>"))
            .ToArray();
        byte[] utf16 = new byte[] { 0xFF, 0xFE }
            .Concat(new UnicodeEncoding(false, false).GetBytes("<p>A"))
            .Concat(new byte[] { 0x00, 0xD8 })
            .Concat(new UnicodeEncoding(false, false).GetBytes("B</p>"))
            .ToArray();

        foreach (byte[] html in new[] { utf8, utf16 }) {
            using var syncStream = new MemoryStream(html);
            HtmlSemanticBlock syncParagraph = Assert.Single(HtmlConversionDocument.Load(syncStream)
                .SemanticDocument.Sections.SelectMany(section => section.Blocks));
            Assert.Equal("A\uFFFDB", syncParagraph.Text);

            using var asyncStream = new MemoryStream(html);
            HtmlSemanticBlock asyncParagraph = Assert.Single((await HtmlConversionDocument.LoadAsync(asyncStream))
                .SemanticDocument.Sections.SelectMany(section => section.Blocks));
            Assert.Equal("A\uFFFDB", asyncParagraph.Text);
        }
    }

    [Fact]
    public void HtmlConversionDocument_InvalidCharsetAttributeRejectsLegacyContentFallbackOnSameMeta() {
        byte[] prefix = Encoding.ASCII.GetBytes(
            "<meta charset='invalid' http-equiv='content-type' content='text/html;charset=windows-1251'>"
            + "<meta charset='windows-1252'><p>caf");
        byte[] html = prefix.Concat(new byte[] { 0xE9 }).Concat(Encoding.ASCII.GetBytes("</p>")).ToArray();
        using var stream = new MemoryStream(html);

        HtmlSemanticBlock paragraph = Assert.Single(HtmlConversionDocument.Load(stream)
            .SemanticDocument.Sections.SelectMany(section => section.Blocks));

        Assert.Equal("café", paragraph.Text);
    }

    [Fact]
    public async Task HtmlConversionDocument_LoadAsyncUsesCancellableReadsForSeekablePrescan() {
        using var stream = new AsyncOnlySeekableStream(Encoding.UTF8.GetBytes("<p>Body</p>"));
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            HtmlConversionDocument.LoadAsync(stream, cancellationToken: cancellation.Token));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HtmlConversionDocument_UndeclaredLegacyBytesUseTheWhatwgDefault(bool utf8) {
        // No BOM and no meta charset: browsers keep valid UTF-8 and otherwise read windows-1252.
        byte[] text = utf8 ? Encoding.UTF8.GetBytes("café – €") : new byte[] { 0x63, 0x61, 0x66, 0xE9, 0x20, 0x96, 0x20, 0x80 };
        byte[] html = Encoding.ASCII.GetBytes("<p>").Concat(text).Concat(Encoding.ASCII.GetBytes("</p>")).ToArray();

        HtmlConversionDocument[] conversions = {
            HtmlConversionDocument.Load(new MemoryStream(html)),
            await HtmlConversionDocument.LoadAsync(new MemoryStream(html))
        };

        Assert.All(conversions, conversion => Assert.Contains(
            conversion.SemanticDocument.Sections.SelectMany(section => section.Blocks),
            block => block.Text == "café – €"));
    }

    [Fact]
    public async Task HtmlConversionDocument_LegacyBytesUseACharsetDeclaredAfterTheFirstKilobyte() {
        // The Cyrillic title stands before the declaration, and the ones in the comment and the script are not declarations.
        byte[] html = Encoding.ASCII.GetBytes("<html><head><title>").Concat(new byte[] { 0xCF, 0xF0 }).Concat(Encoding.ASCII.GetBytes(
            "</title><!-- <meta charset='windows-1252'> " + new string('x', 20000) + "--><script>'<meta charset=\"windows-1252\">'</script>"
            + "<meta charset='windows-1251'></head><body><p>")).Concat(new byte[] { 0xCF, 0xF0, 0xE8 }).Concat(Encoding.ASCII.GetBytes("</p>")).ToArray();

        HtmlConversionDocument[] conversions = {
            HtmlConversionDocument.Load(new MemoryStream(html)),
            await HtmlConversionDocument.LoadAsync(new MemoryStream(html)),
            HtmlConversionDocument.Load(new ForwardOnlyStream(html))
        };

        Assert.All(conversions, conversion => Assert.Contains(
            conversion.SemanticDocument.Sections.SelectMany(section => section.Blocks), block => block.Text == "\u041F\u0440\u0438"));
    }

    [Theory]
    [InlineData("<svg><xmp/></svg>")]
    [InlineData("<svg viewBox='0 0 1 1'><svg/><title/></svg>")]
    [InlineData("<math><style /></math>")]
    public void HtmlConversionDocument_LegacyBytesUseACharsetDeclaredAfterAnEmptyElementOfAPicture(string picture) {
        byte[] html = Encoding.ASCII.GetBytes("<!--" + new string('x', 2000) + "-->" + picture + "<meta charset=windows-1251><p>")
            .Concat(new byte[] { 0xCF, 0xF0, 0xE8 }).Concat(Encoding.ASCII.GetBytes("</p>")).ToArray();

        Assert.Contains(HtmlConversionDocument.Load(new MemoryStream(html)).SemanticDocument.Sections.SelectMany(section => section.Blocks), block => block.Text == "\u041F\u0440\u0438");
    }

    [Fact]
    public void HtmlConversionDocument_LegacyBytesIgnoreDeclarationsThatDoNotCount() {
        byte[] invalid = { 0xE9 };
        // The script goes on after a name that only starts like its own. The second declaration stands past the searched 64 KiB.
        foreach (string between in new[] {
            "<!--" + new string('x', 2000) + "--><script>let s = \"</scripting><meta charset=windows-1251>\";</script>",
            "<!--" + new string('x', 2000) + "--><xmp><meta charset=windows-1251></xmp>",
            // Outside a picture the slash means nothing, so the text of the title goes on.
            "<!--" + new string('x', 2000) + "--><svg></svg><title/><meta charset=windows-1251></title>",
            "<!--" + new string('x', 65900) + "--><meta charset=windows-1251>"
        }) {
            byte[] html = Encoding.ASCII.GetBytes("<title>a").Concat(invalid).Concat(Encoding.ASCII.GetBytes("</title>" + between + "<p>caf")).Concat(invalid).Concat(Encoding.ASCII.GetBytes("</p>")).ToArray();
            Assert.Contains(HtmlConversionDocument.Load(new MemoryStream(html)).SemanticDocument.Sections.SelectMany(section => section.Blocks), block => block.Text == "caf\u00E9");
        }
    }

    [Fact]
    public async Task HtmlConversionDocument_LoadAsyncSniffsUndeclaredBytesWithoutSynchronousReads() {
        byte[] html = Encoding.ASCII.GetBytes("<p>").Concat(Encoding.UTF8.GetBytes("café")).Concat(Encoding.ASCII.GetBytes("</p>")).ToArray();

        HtmlConversionDocument conversion = await HtmlConversionDocument.LoadAsync(new AsyncOnlyStream(html));

        Assert.Contains(conversion.SemanticDocument.Sections.SelectMany(section => section.Blocks), block => block.Text == "café");
    }

    [Theory]
    [InlineData(7)]
    [InlineData(4096)]
    [InlineData(1024 * 1024)]
    public async Task HtmlConversionDocument_UndeclaredInputEndingInALegacyByteUsesWindows1252(int length) {
        // The last byte is not UTF-8: inside the prescan prefix, past it, and as the last byte of the 1 MiB window.
        // Seekable and forward-only streams must agree, and an input ending at the window bound is a complete input.
        byte[] html = Encoding.ASCII.GetBytes("<p>" + new string('a', length - 7) + "caf").Concat(new byte[] { 0xE9 }).ToArray();

        HtmlConversionDocument[] conversions = {
            HtmlConversionDocument.Load(new ForwardOnlyStream(html)),
            await HtmlConversionDocument.LoadAsync(new ForwardOnlyStream(html)),
            HtmlConversionDocument.Load(new MemoryStream(html, writable: false)),
            await HtmlConversionDocument.LoadAsync(new MemoryStream(html, writable: false))
        };

        Assert.All(conversions, conversion => Assert.Contains(
            conversion.SemanticDocument.Sections.SelectMany(section => section.Blocks), block => block.Text.EndsWith("café", StringComparison.Ordinal)));
    }

    [Fact]
    public void HtmlConversionDocument_ProviderWithoutWindows1252KeepsReplacementCharacters() {
        // The invalid byte is mid-text: .NET Framework's StreamReader drops an incomplete sequence at the very end.
        byte[] html = Encoding.ASCII.GetBytes("<p>caf").Concat(new byte[] { 0xE9 }).Concat(Encoding.ASCII.GetBytes(" bar</p>")).ToArray();

        HtmlConversionDocument conversion = HtmlConversionDocument.Load(new MemoryStream(html, writable: false),
            new HtmlLoadOptions { EncodingProvider = new Utf8OnlyEncodingProvider() });

        Assert.Contains(conversion.SemanticDocument.Sections.SelectMany(section => section.Blocks), block => block.Text == "caf\uFFFD bar");
    }

    private sealed class Utf8OnlyEncodingProvider : IHtmlEncodingProvider {
        public Encoding? ResolveLabel(string label) => label.Equals("utf-8", StringComparison.OrdinalIgnoreCase) ? Encoding.UTF8 : null;
        public Encoding? ResolveMetaContent(string content) => null;
    }

    private sealed class ForwardOnlyStream : Stream {
        private readonly MemoryStream _inner;
        public ForwardOnlyStream(byte[] buffer) => _inner = new MemoryStream(buffer, writable: false);
        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private sealed class AsyncOnlyStream : Stream {
        private readonly MemoryStream _inner;
        public AsyncOnlyStream(byte[] buffer) => _inner = new MemoryStream(buffer, writable: false);
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _inner.Length;
        public override long Position { get => _inner.Position; set => _inner.Position = value; }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException("Synchronous reads are not supported.");
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            Task.FromResult(_inner.Read(buffer, offset, count));
#if NET8_0_OR_GREATER
        public override ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) =>
            new(_inner.Read(buffer.Span));
#endif
        public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);
        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    [Fact]
    public async Task HtmlConversionDocument_ExplicitEncodingOverridesConflictingBom() {
        byte[] prefix = new byte[] { 0xEF, 0xBB, 0xBF }
            .Concat(Encoding.ASCII.GetBytes("<p>caf"))
            .ToArray();
        byte[] html = prefix.Concat(new byte[] { 0xE9 }).Concat(Encoding.ASCII.GetBytes("</p>")).ToArray();
        var options = new HtmlLoadOptions { Encoding = Encoding.GetEncoding("iso-8859-1") };
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".html");
        File.WriteAllBytes(path, html);
        try {
            using var stream = new MemoryStream(html);
            HtmlConversionDocument[] conversions = {
                HtmlConversionDocument.Load(stream, options),
                await HtmlConversionDocument.LoadAsync(new MemoryStream(html), options),
                HtmlConversionDocument.Load(path, options),
                await HtmlConversionDocument.LoadAsync(path, options)
            };

            Assert.All(conversions, conversion => Assert.Contains(
                conversion.SemanticDocument.Sections.SelectMany(section => section.Blocks),
                block => block.Text == "café"));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void HtmlDataUri_DecodeTextHonorsDeclaredCharset() {
        Assert.True(HtmlDataUri.TryParse(
            "data:text/plain;charset=iso-8859-1;base64,6Q==",
            out HtmlDataUri dataUri));

        Assert.Equal("é", dataUri.DecodeText());
    }

    [Theory]
    [InlineData("iso-8859-1")]
    [InlineData("us-ascii")]
    public void HtmlDataUri_DecodeTextUsesWebEncodingAliases(string charset) {
        Assert.True(HtmlDataUri.TryParse(
            $"data:text/plain;charset={charset};base64,gA==",
            out HtmlDataUri dataUri));

        Assert.Equal("€", dataUri.DecodeText());
    }

    [Theory]
    [InlineData("data:text/plain;charset=bogus,hello")]
    [InlineData("data:text/plain;charset=utf-8,%FF")]
    public void HtmlDataUri_TryDecodeTextReturnsFalseForCharsetFailures(string source) {
        Assert.True(HtmlDataUri.TryParse(source, out HtmlDataUri dataUri));

        Assert.False(dataUri.TryDecodeText(out string text));
        Assert.Equal(string.Empty, text);
    }

    [Fact]
    public void HtmlDataUri_TryDecodeTextRejectsSingleQuotedCharsetToken() {
        Assert.True(HtmlDataUri.TryParse(
            "data:text/plain;charset='windows-1252',caf%C3%A9",
            out HtmlDataUri dataUri));

        Assert.False(dataUri.TryDecodeText(out string text));
        Assert.Equal(string.Empty, text);
    }

    [Fact]
    public void HtmlDataUri_TryDecodeTextRejectsUnterminatedQuotedCharset() {
        Assert.True(HtmlDataUri.TryParse(
            "data:text/plain;charset=\"windows-1252,%C3%A9",
            out HtmlDataUri dataUri));

        Assert.False(dataUri.TryDecodeText(out string text));
        Assert.Equal(string.Empty, text);
    }

    [Fact]
    public void HtmlStylesheetDecoderRejectsSingleQuotedCharsetToken() {
        byte[] stylesheet = Encoding.UTF8.GetBytes(".label::before{content:'café';}");

        Assert.False(HtmlRenderStylesheetText.TryDecode(
            stylesheet,
            "text/css; charset='windows-1252'",
            out string css));
        Assert.Equal(string.Empty, css);
    }

    [Theory]
    [InlineData("text/css; charset=\"windows-1252")]
    [InlineData("text/css; title=\"unterminated; charset=windows-1252")]
    public void HtmlStylesheetDecoderRejectsUnterminatedQuotedContentTypeParameter(string contentType) {
        byte[] stylesheet = Encoding.UTF8.GetBytes(".café{color:red}");

        Assert.False(HtmlRenderStylesheetText.TryDecode(stylesheet, contentType, out string css));
        Assert.Equal(string.Empty, css);
    }

    [Fact]
    public void HtmlStylesheetDecoderHonorsContentTypeAndCssCharset() {
        byte[] body = Encoding.ASCII.GetBytes(".label::before{content:'");
        byte[] suffix = Encoding.ASCII.GetBytes("';}");
        byte[] contentTypeBytes = body.Concat(new byte[] { 0xE9 }).Concat(suffix).ToArray();
        Assert.True(HtmlRenderStylesheetText.TryDecode(
            contentTypeBytes,
            "text/css; charset=windows-1252",
            out string contentTypeCss));

        byte[] declaration = Encoding.ASCII.GetBytes("@charset \"windows-1252\";.label::before{content:'");
        byte[] declarationBytes = declaration.Concat(new byte[] { 0xE9 }).Concat(suffix).ToArray();
        Assert.True(HtmlRenderStylesheetText.TryDecode(declarationBytes, "text/css", out string declaredCss));

        Assert.Contains("é", contentTypeCss, StringComparison.Ordinal);
        Assert.Contains("é", declaredCss, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("text/css; charset=us-ascii", null)]
    [InlineData("text/css", "@charset \"iso-8859-1\";")]
    public void HtmlStylesheetDecoderUsesWebEncodingAliases(string contentType, string? declaration) {
        byte[] prefix = Encoding.ASCII.GetBytes((declaration ?? string.Empty) + ".label::before{content:'");
        byte[] suffix = Encoding.ASCII.GetBytes("';}");
        byte[] stylesheet = prefix.Concat(new byte[] { 0x80 }).Concat(suffix).ToArray();

        Assert.True(HtmlRenderStylesheetText.TryDecode(stylesheet, contentType, out string css));
        Assert.Contains("€", css, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("utf-16")]
    [InlineData("utf-16le")]
    [InlineData("utf-16be")]
    public void HtmlStylesheetDecoderTreatsDeclaredUtf16LabelsAsUtf8(string charset) {
        byte[] stylesheet = Encoding.UTF8.GetBytes(".café{color:red}");

        Assert.True(HtmlRenderStylesheetText.TryDecode(
            stylesheet,
            $"text/css; charset={charset}",
            out string contentTypeCss));
        Assert.Equal(".café{color:red}", contentTypeCss);

        byte[] declared = Encoding.UTF8.GetBytes($"@charset \"{charset}\";.café{{color:red}}");
        Assert.True(HtmlRenderStylesheetText.TryDecode(declared, "text/css", out string declaredCss));
        Assert.Equal($"@charset \"{charset}\";.café{{color:red}}", declaredCss);
    }

    [Fact]
    public void HtmlStylesheetDecoderHonorsUtf16BomOverDeclaredEncoding() {
        var utf16 = new UnicodeEncoding(false, true, true);
        byte[] stylesheet = utf16.GetPreamble()
            .Concat(utf16.GetBytes(".café{color:red}"))
            .ToArray();

        Assert.True(HtmlRenderStylesheetText.TryDecode(
            stylesheet,
            "text/css; charset=utf-16be",
            out string css));
        Assert.Equal(".café{color:red}", css);
    }

    [Fact]
    public void HtmlStylesheetDecoderIgnoresNonCanonicalCharsetDeclaration() {
        byte[] stylesheet = Encoding.UTF8.GetBytes("@charset 'windows-1252';.café{color:red}");

        Assert.True(HtmlRenderStylesheetText.TryDecode(stylesheet, "text/css", out string css));
        Assert.Contains("café", css, StringComparison.Ordinal);
        Assert.DoesNotContain("cafÃ©", css, StringComparison.Ordinal);
    }

    [Fact]
    public void HtmlStylesheetDecoderParsesContentTypeParametersOutsideQuotedValues() {
        byte[] utf8Stylesheet = Encoding.UTF8.GetBytes(".café{color:red}");
        Assert.True(HtmlRenderStylesheetText.TryDecode(
            utf8Stylesheet,
            "text/css; title=\"x;charset=windows-1252\"",
            out string utf8Css));
        Assert.Contains("café", utf8Css, StringComparison.Ordinal);
        Assert.DoesNotContain("cafÃ©", utf8Css, StringComparison.Ordinal);

        Assert.True(HtmlRenderStylesheetText.TryDecode(
            utf8Stylesheet,
            "text/css; title=\"x\\\";charset=windows-1252\"",
            out string escapedQuoteCss));
        Assert.Contains("café", escapedQuoteCss, StringComparison.Ordinal);

        byte[] prefix = Encoding.ASCII.GetBytes(".label::before{content:'");
        byte[] suffix = Encoding.ASCII.GetBytes("';}");
        byte[] windows1252Stylesheet = prefix.Concat(new byte[] { 0xE9 }).Concat(suffix).ToArray();
        Assert.True(HtmlRenderStylesheetText.TryDecode(
            windows1252Stylesheet,
            "text/css; title=\"x;charset=utf-8\"; charset=\"windows-1252\"",
            out string windows1252Css));
        Assert.Contains("é", windows1252Css, StringComparison.Ordinal);
    }

    private static byte[] BuildWindows1252Html() {
        byte[] prefix = Encoding.ASCII.GetBytes("<meta charset='windows-1252'><p>caf");
        byte[] suffix = Encoding.ASCII.GetBytes("</p>");
        return prefix.Concat(new byte[] { 0xE9 }).Concat(suffix).ToArray();
    }

    private sealed class NonSeekableInputStream : Stream {
        private readonly MemoryStream _inner;

        internal NonSeekableInputStream(byte[] bytes) {
            _inner = new MemoryStream(bytes, writable: false);
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, count);
        public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
            _inner.ReadAsync(buffer, offset, count, cancellationToken);
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }

    private sealed class AsyncOnlySeekableStream : MemoryStream {
        internal AsyncOnlySeekableStream(byte[] bytes) : base(bytes, writable: false) { }

        public override int Read(byte[] buffer, int offset, int count) =>
            throw new InvalidOperationException("The async load path must not use synchronous prefix reads.");
    }

    [Fact]
    public void HtmlDocumentParser_ResolvesBaseElementAgainstFallbackBaseUri() {
        var document = HtmlDocumentParser.ParseDocument("""<base href="images/"><p>Body</p>""");

        Uri? baseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(
            document,
            new Uri("https://example.test/articles/2026/"));

        Assert.Equal("https://example.test/articles/2026/images/", baseUri?.AbsoluteUri);
        Assert.Equal(document.Body, HtmlDocumentParser.GetConversionRoot(document, useBodyContentsOnly: true));
    }

    [Fact]
    public void HtmlDocumentParser_ResolvesProtocolRelativeBaseElementAgainstWebSchemeWhenFallbackIsFile() {
        var document = HtmlDocumentParser.ParseDocument("""<base href="//cdn.example.test/assets/"><img src="logo.png">""");

        Uri? baseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(
            document,
            new Uri("file:///C:/content/page.html"));

        Assert.Equal("https://cdn.example.test/assets/", baseUri?.AbsoluteUri);
    }

    [Fact]
    public void HtmlImageSourceResolver_ResolvesPictureSourceSetAgainstBaseUri() {
        var document = HtmlDocumentParser.ParseDocument("""
<picture>
  <source media="(min-width: 800px)" srcset="media/wide.webp 1x, media/wide@2x.webp 2x">
  <img src="media/fallback.png" alt="Storm">
</picture>
""");

        var picture = document.QuerySelector("picture")!;
        string source = HtmlImageSourceResolver.ResolvePictureSource(
            picture,
            new Uri("https://example.test/news/2026/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile());

        Assert.Equal("https://example.test/news/2026/media/wide.webp", source);

        string normalized = HtmlImageSourceResolver.ResolveNormalizedSrcSetAttributes(
            picture.QuerySelector("source")!,
            new Uri("https://example.test/news/2026/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile(),
            "srcset");

        Assert.Equal("https://example.test/news/2026/media/wide.webp 1x, https://example.test/news/2026/media/wide@2x.webp 2x", normalized);
    }

    [Fact]
    public void HtmlImageSourceResolver_OrdersParentPictureSourcesBeforeImageFallback() {
        var document = HtmlDocumentParser.ParseDocument("""
<picture>
  <source srcset="media/hero.webp 1x">
  <img src="media/fallback.png" alt="Hero">
</picture>
""");

        var image = document.QuerySelector("img")!;
        IReadOnlyList<string> candidates = HtmlImageSourceResolver.ResolveImageSourceCandidates(
            image,
            new Uri("https://example.test/news/2026/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile());

        Assert.Collection(
            candidates,
            source => Assert.Equal("https://example.test/news/2026/media/hero.webp", source),
            source => Assert.Equal("https://example.test/news/2026/media/fallback.png", source));

        string resolved = HtmlImageSourceResolver.ResolveImageSource(
            image,
            new Uri("https://example.test/news/2026/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile());

        Assert.Equal("https://example.test/news/2026/media/hero.webp", resolved);
    }

    [Fact]
    public void HtmlImageSourceResolver_UsesLazyAttributesBeforePlaceholderSource() {
        var document = HtmlDocumentParser.ParseDocument("""<img src="data:image/gif;base64,AAAA" data-lazy-src="media/photo.png">""");
        string source = HtmlImageSourceResolver.ResolveImageSource(
            document.QuerySelector("img")!,
            new Uri("https://example.test/gallery/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile());

        Assert.Equal("https://example.test/gallery/media/photo.png", source);
    }

    [Fact]
    public void HtmlImageSourceResolver_UsesSourceSetBeforeImageSourceFallback() {
        var document = HtmlDocumentParser.ParseDocument("""<img src="media/fallback.png" srcset="media/hero.webp 1x" alt="Hero">""");
        var image = document.QuerySelector("img")!;

        IReadOnlyList<string> candidates = HtmlImageSourceResolver.ResolveImageSourceCandidates(
            image,
            new Uri("https://example.test/gallery/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile());

        Assert.Collection(
            candidates,
            source => Assert.Equal("https://example.test/gallery/media/hero.webp", source),
            source => Assert.Equal("https://example.test/gallery/media/fallback.png", source));
        Assert.Equal(
            "https://example.test/gallery/media/hero.webp",
            HtmlImageSourceResolver.ResolveImageSource(image, new Uri("https://example.test/gallery/"), HtmlUrlPolicy.CreateOfficeIMOProfile()));
    }

    [Fact]
    public void HtmlImageSourceResolver_LimitsResponsiveCandidatesAndKeepsImageFallback() {
        var document = HtmlDocumentParser.ParseDocument("""
<picture>
  <source srcset="media/one.webp 1x, media/one.webp 2x, media/two.webp 3x, media/three.webp 4x">
  <img src="media/fallback.png" srcset="media/four.webp 4x" alt="Hero">
</picture>
""");
        var image = document.QuerySelector("img")!;

        IReadOnlyList<string> candidates = HtmlImageSourceResolver.ResolveImageSourceCandidates(
            image,
            new Uri("https://example.test/gallery/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile(),
            allowParentPictureFallback: true,
            maxResponsiveCandidates: 2);

        Assert.Collection(
            candidates,
            source => Assert.Equal("https://example.test/gallery/media/one.webp", source),
            source => Assert.Equal("https://example.test/gallery/media/fallback.png", source));
    }

    [Fact]
    public void HtmlImageSourceResolver_CountsRejectedSrcSetEntriesTowardExpansionLimit() {
        var document = HtmlDocumentParser.ParseDocument("""
<img srcset="javascript:alert(1) 1x, javascript:alert(2) 2x, media/good.webp 3x" src="media/fallback.png" alt="Hero">
""");
        var image = document.QuerySelector("img")!;

        IReadOnlyList<string> candidates = HtmlImageSourceResolver.ResolveImageSourceCandidates(
            image,
            new Uri("https://example.test/gallery/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile(),
            allowParentPictureFallback: true,
            maxResponsiveCandidates: 2);

        var source = Assert.Single(candidates);
        Assert.Equal("https://example.test/gallery/media/fallback.png", source);
    }

    [Fact]
    public void HtmlImageSourceResolver_CountsDuplicateSrcSetEntriesTowardExpansionLimit() {
        var document = HtmlDocumentParser.ParseDocument("""
<img srcset="media/one.webp 1x, media/one.webp 2x, media/two.webp 3x" src="media/fallback.png" alt="Hero">
""");
        var image = document.QuerySelector("img")!;

        IReadOnlyList<string> candidates = HtmlImageSourceResolver.ResolveImageSourceCandidates(
            image,
            new Uri("https://example.test/gallery/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile(),
            allowParentPictureFallback: true,
            maxResponsiveCandidates: 2);

        Assert.Collection(
            candidates,
            source => Assert.Equal("https://example.test/gallery/media/one.webp", source),
            source => Assert.Equal("https://example.test/gallery/media/fallback.png", source));
    }

    [Fact]
    public void HtmlImageSourceResolver_CountsRejectedPictureUrlAttributesTowardExpansionLimit() {
        var document = HtmlDocumentParser.ParseDocument("""
<picture>
  <source src="javascript:alert(1)" data-lazy-src="media/good.webp">
  <img src="media/fallback.png" alt="Hero">
</picture>
""");
        var image = document.QuerySelector("img")!;

        IReadOnlyList<string> candidates = HtmlImageSourceResolver.ResolveImageSourceCandidates(
            image,
            new Uri("https://example.test/gallery/"),
            HtmlUrlPolicy.CreateOfficeIMOProfile(),
            allowParentPictureFallback: true,
            maxResponsiveCandidates: 1);

        var source = Assert.Single(candidates);
        Assert.Equal("https://example.test/gallery/media/fallback.png", source);
    }

    [Fact]
    public void HtmlSrcSetParser_CanLimitCandidateExpansion() {
        IReadOnlyList<HtmlSrcSetCandidate> candidates = HtmlSrcSetParser.Parse(
            "one.png 1x, two.png 2x, three.png 3x",
            maxCandidates: 2);

        Assert.Collection(
            candidates,
            candidate => Assert.Equal("one.png", candidate.Url),
            candidate => Assert.Equal("two.png", candidate.Url));
    }

    [Theory]
    [InlineData("small.png,large.png 2x", "small.png,large.png")]
    [InlineData("small.png?v=1,large.png?v=1 2x", "small.png?v=1,large.png?v=1")]
    [InlineData("small,large 2x", "small,large")]
    [InlineData("image?w=200,image?w=400 2x", "image?w=200,image?w=400")]
    public void HtmlSrcSetParser_PreservesCommasInsideUrlToken(string sourceSet, string expectedUrl) {
        HtmlSrcSetCandidate candidate = Assert.Single(HtmlSrcSetParser.Parse(sourceSet));

        Assert.Equal(expectedUrl, candidate.Url);
        Assert.Equal("2x", candidate.Descriptor);
    }

    [Fact]
    public void HtmlSrcSetParser_PreservesCommaValuedQueryStringsBeforeFollowingCandidate() {
        IReadOnlyList<HtmlSrcSetCandidate> candidates = HtmlSrcSetParser.Parse("photo.jpg?tags=red,blue 1x, photo@2x.jpg 2x");

        Assert.Collection(
            candidates,
            candidate => {
                Assert.Equal("photo.jpg?tags=red,blue", candidate.Url);
                Assert.Equal("1x", candidate.Descriptor);
            },
            candidate => {
                Assert.Equal("photo@2x.jpg", candidate.Url);
                Assert.Equal("2x", candidate.Descriptor);
            });
    }

    [Fact]
    public void HtmlSrcSetParser_SplitsDataUriCandidateBeforeFollowingUrl() {
        IReadOnlyList<HtmlSrcSetCandidate> candidates = HtmlSrcSetParser.Parse("data:image/png;base64,AAAA, https://cdn.test/fallback.png 2x");

        Assert.Collection(
            candidates,
            candidate => {
                Assert.Equal("data:image/png;base64,AAAA", candidate.Url);
                Assert.Equal(string.Empty, candidate.Descriptor);
            },
            candidate => {
                Assert.Equal("https://cdn.test/fallback.png", candidate.Url);
                Assert.Equal("2x", candidate.Descriptor);
            });
    }

    [Fact]
    public void HtmlSrcSetParser_PreservesLiteralCommasInsideDataUriPayloads() {
        const string dataUri = "data:image/svg+xml,%3Csvg%20xmlns='http://www.w3.org/2000/svg'%3E%3C!--foo,bar.png--%3E%3C/svg%3E";

        HtmlSrcSetCandidate candidate = Assert.Single(HtmlSrcSetParser.Parse(dataUri + " 1x"));

        Assert.Equal(dataUri, candidate.Url);
        Assert.Equal("1x", candidate.Descriptor);
    }

    [Theory]
    [InlineData("image.png 1x 2x")]
    [InlineData("image.png 100w 2x")]
    [InlineData("image.png 100h")]
    [InlineData("image.png 0w")]
    [InlineData("image.png nope")]
    public void HtmlSrcSetParser_DiscardsCandidatesWithInvalidDescriptorCombinations(string sourceSet) {
        Assert.Empty(HtmlSrcSetParser.Parse(sourceSet));
    }

    [Theory]
    [InlineData("+1x")]
    [InlineData("1.x")]
    [InlineData("1.e2x")]
    [InlineData("1e+x")]
    [InlineData("NaNx")]
    [InlineData("Infinityx")]
    [InlineData("1e309x")]
    [InlineData("1e-400x")]
    [InlineData("0x")]
    [InlineData("-0x")]
    [InlineData("-1x")]
    public void HtmlSrcSetParser_DiscardsInvalidDensityDescriptors(string descriptor) {
        Assert.Empty(HtmlSrcSetParser.Parse("image.png " + descriptor));
    }

    [Theory]
    [InlineData("image.png", "")]
    [InlineData("image.png 1x", "1x")]
    [InlineData("image.png 1.5x", "1.5x")]
    [InlineData("image.png .5x", ".5x")]
    [InlineData("image.png 1e2x", "1e2x")]
    [InlineData("image.png 1E-2x", "1E-2x")]
    [InlineData("image.png 1e+2x", "1e+2x")]
    [InlineData("image.png 100w", "100w")]
    [InlineData("image.png 100w 50h", "100w 50h")]
    public void HtmlSrcSetParser_PreservesValidDescriptors(string sourceSet, string descriptor) {
        HtmlSrcSetCandidate candidate = Assert.Single(HtmlSrcSetParser.Parse(sourceSet));

        Assert.Equal(descriptor, candidate.Descriptor);
    }

    [Fact]
    public void HtmlImageDataUri_ParsesAndDecodesBase64Images() {
        string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\"/>";
        string dataUri = "data:image/svg+xml;base64," + Convert.ToBase64String(Encoding.UTF8.GetBytes(svg));

        Assert.True(HtmlImageDataUri.TryParse(dataUri, out var image));
        Assert.True(image.IsBase64);
        Assert.Equal("image/svg+xml", image.MediaType);
        Assert.Equal(".svg", image.FileExtension);
        Assert.Equal(svg, image.DecodeText());
        Assert.Equal(Encoding.UTF8.GetByteCount(svg), image.EstimateDecodedByteCount());
    }

    [Fact]
    public void HtmlImageDataUri_TryDecodeBytesReturnsFalseForBadEscapes() {
        Assert.True(HtmlImageDataUri.TryParse("data:image/png;base64,%ZZ", out var image));
        Assert.True(image.IsBase64);
        Assert.False(image.TryDecodeBytes(out byte[] bytes));
        Assert.Empty(bytes);
    }

    [Fact]
    public void HtmlImageDataUri_DecodesNonBase64PercentEscapesAsBytes() {
        Assert.True(HtmlImageDataUri.TryParse("data:image/png,%89PNG%0D%0A%1A%0A", out var image));

        Assert.False(image.IsBase64);
        Assert.Equal(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }, image.DecodeBytes());
        Assert.Equal(8, image.EstimateDecodedByteCount());
    }

    [Fact]
    public void HtmlImageDataUri_MatchesOnlyExactBase64Flag() {
        string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\"/>";
        string dataUri = "data:image/svg+xml;name=base64," + Uri.EscapeDataString(svg);

        Assert.True(HtmlImageDataUri.TryParse(dataUri, out var image));
        Assert.False(image.IsBase64);
        Assert.Equal(svg, image.DecodeText());
    }

    [Fact]
    public void HtmlImageDataUri_IgnoresBase64WhitespaceWhenEstimatingDecodedBytes() {
        Assert.True(HtmlImageDataUri.TryParse("data:image/png;base64,QUJD%0A", out var image));

        Assert.True(image.IsBase64);
        Assert.Equal(3, image.EstimateDecodedByteCount());
        Assert.Equal(new byte[] { 65, 66, 67 }, image.DecodeBytes());
    }

    [Fact]
    public void HtmlUrlPolicyEvaluator_RejectsScriptUrlsAndCanResolveRelativeUrls() {
        var policy = HtmlUrlPolicy.CreateWebOnlyProfile();

        string rejected = HtmlUrlPolicyEvaluator.ResolveUrl("javascript:alert(1)", new Uri("https://example.test/"), policy);
        string resolved = HtmlUrlPolicyEvaluator.ResolveUrl("../docs/index.html", new Uri("https://example.test/news/2026/"), policy);
        string rootRelative = HtmlUrlPolicyEvaluator.ResolveUrl("/img/demo.png", new Uri("https://example.test/news/2026/"), policy);

        Assert.Equal(string.Empty, rejected);
        Assert.Equal("https://example.test/news/docs/index.html", resolved);
        Assert.Equal("https://example.test/img/demo.png", rootRelative);
    }

    [Fact]
    public void HtmlUrlPolicyEvaluator_TransformsResolvedUrlsAndRevalidatesTransformOutput() {
        var policy = HtmlUrlPolicy.CreateWebOnlyProfile();
        policy.ResolvedUrlTransform = value => value.Replace(
            "https://example.test/book/",
            "/library/book::");

        string resolved = HtmlUrlPolicyEvaluator.ResolveUrl(
            "images/cover.png",
            new Uri("https://example.test/book/"),
            policy);

        Assert.Equal("/library/book::images/cover.png", resolved);
        Assert.NotNull(policy.Clone().ResolvedUrlTransform);

        policy.ResolvedUrlTransform = static _ => "javascript:alert(1)";
        Assert.Equal(
            string.Empty,
            HtmlUrlPolicyEvaluator.ResolveUrl("images/cover.png", new Uri("https://example.test/book/"), policy));
    }

    [Fact]
    public void HtmlUrlPolicyEvaluator_ResolvesProtocolRelativeUrlsAgainstWebSchemeWhenBaseIsFile() {
        var policy = HtmlUrlPolicy.CreateWebOnlyProfile();

        string resolved = HtmlUrlPolicyEvaluator.ResolveUrl("//cdn.example.test/app.png", new Uri("file:///C:/content/page.html"), policy);

        Assert.Equal("https://cdn.example.test/app.png", resolved);
    }

    [Fact]
    public void HtmlUrlPolicyEvaluator_ResolvesProtocolRelativeUrlsWithoutBaseAgainstHttps() {
        var policy = HtmlUrlPolicy.CreateOfficeIMOProfile();

        string resolved = HtmlUrlPolicyEvaluator.ResolveUrl("//cdn.example.test/app.png", null, policy);

        Assert.Equal("https://cdn.example.test/app.png", resolved);
    }

    // The expected addresses are what headless Chromium makes of the same text.
    [Theory]
    [InlineData("/\\cdn.test/a", "https://cdn.test/a")]
    [InlineData("\\/cdn.test/a", "https://cdn.test/a")]
    [InlineData("\\\\cdn.test/a", "https://cdn.test/a")]
    [InlineData("///cdn.test/a", "https://cdn.test/a")]
    [InlineData("/\t/cdn.test/a", "https://cdn.test/a")]
    [InlineData(" \u0001//cdn.test/a", "https://cdn.test/a")]
    [InlineData("https:\\\\cdn.test\\a", "https://cdn.test/a")]
    [InlineData("ht\ntps://cdn.test/a", "https://cdn.test/a")]
    [InlineData("http:/cdn.test/a", "http://cdn.test/a")]
    [InlineData("https:/a", "https://example.test/a")]
    [InlineData("https:a:b", "https://example.test/news/a:b")]
    public void HtmlUrlPolicyEvaluator_JudgesTheAddressABrowserUses(string rawUrl, string expected) {
        var page = new Uri("https://example.test/news/page.html");
        string? judged = null;
        var web = HtmlUrlPolicy.CreateWebResourceProfile();
        web.ResolvedUrlTransform = value => judged = value;

        Assert.Equal(expected, HtmlUrlPolicyEvaluator.ResolveUrl(rawUrl, page, web));
        Assert.Equal(expected, judged);

        var embedded = HtmlUrlPolicy.CreateEmbeddedResourceProfile();
        Assert.False(HtmlUrlPolicyEvaluator.IsAllowed(rawUrl, embedded));
        if (!expected.StartsWith("https://example.test/", StringComparison.Ordinal))
            Assert.Equal(string.Empty, HtmlUrlPolicyEvaluator.ResolveUrl(rawUrl, page, embedded));
    }

    [Theory]
    [InlineData("images\\a.png")]
    [InlineData("a//b?x=\\\\c")]
    [InlineData("/a/\\b")]
    [InlineData("./a:b")]
    [InlineData("?q=//a")]
    public void HtmlUrlPolicyEvaluator_KeepsOrdinaryRelativeUrlsAsWritten(string rawUrl) =>
        Assert.Equal(rawUrl, HtmlUrlPolicyEvaluator.ResolveUrl(rawUrl, null, HtmlUrlPolicy.CreateEmbeddedResourceProfile()));

    [Fact]
    public void BaseElementsResolveTheAddressABrowserUses() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse("<base href=\"/\\cdn.test/a/\"><p>a</p>",
            new HtmlLoadOptions { BaseUri = new Uri("https://example.test/") });
        Assert.Equal("https://cdn.test/a/", document.BaseUri!.AbsoluteUri);
    }

    [Theory]
    [InlineData("java\nscript:alert(1)")]
    [InlineData("vb\rscript:msgbox(1)")]
    [InlineData("java\tscript:alert(1)")]
    public void HtmlUrlPolicyEvaluator_RejectsUrlsWithEmbeddedControlCharacters(string rawUrl) {
        var policy = HtmlUrlPolicy.CreateWebOnlyProfile();

        Assert.False(HtmlUrlPolicyEvaluator.IsAllowed(rawUrl, policy));
        Assert.Equal(string.Empty, HtmlUrlPolicyEvaluator.ResolveUrl(rawUrl, new Uri("https://example.test/"), policy));
    }

    [Theory]
    [InlineData("C:secret.docx")]
    [InlineData("C:\\secret.docx")]
    [InlineData("C:/secret.docx")]
    public void HtmlUrlPolicyEvaluator_RejectsWindowsDrivePathsWhenFileUrlsAreDisallowed(string rawUrl) {
        var policy = HtmlUrlPolicy.CreateHyperlinkProfile();

        Assert.False(HtmlUrlPolicyEvaluator.IsAllowed(rawUrl, policy));
        Assert.Equal(string.Empty, HtmlUrlPolicyEvaluator.ResolveUrl(rawUrl, new Uri("https://example.test/"), policy));
    }
}
