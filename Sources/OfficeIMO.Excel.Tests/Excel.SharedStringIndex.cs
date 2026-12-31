using System.Buffers;
using System.Globalization;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public sealed partial class SharedStringIndexTests {
    [Fact]
    public void IndexedTable_UsesActualCountAndKeepsBorrowedTextUntilDisposal() {
        using OpenXmlPooledPartStream stream = CreateStream(
            "<si><t>first</t></si><si><t></t></si><si><t xml:space=\"preserve\"> </t></si>",
            declaredCount: "2147483647");
        byte[] buffer = stream.BorrowBuffer(out _);
        using SharedStringCache cache = SharedStringCache.Build(() => stream,
            new ExcelReaderOptions { MaxSharedStringItems = 3 });

        Assert.Equal(3, cache.Count);
        Assert.True(stream.CanRead);
        Assert.True(cache.TryGetUtf8(0, out ArraySegment<byte> first));
        Assert.Same(buffer, first.Array);
        Assert.Equal("first", Decode(first));
        Assert.True(cache.TryGetUtf8(1, out ArraySegment<byte> empty));
        Assert.Equal(0, empty.Count);
        Assert.True(cache.TryGetUtf8(2, out ArraySegment<byte> space));
        Assert.Equal(" ", Decode(space));
        Assert.Equal("first", cache.Get(0));
        Assert.Equal(string.Empty, cache.Get(1));
        Assert.Equal(" ", cache.Get(2));
        Assert.Equal("first", Decode(first));
        foreach (int index in new[] { -1, 3, int.MaxValue }) {
            Assert.Null(cache.Get(index));
            Assert.False(cache.TryGetUtf8(index, out _));
        }

        cache.Dispose();
        Assert.False(stream.CanRead);
        Assert.Throws<ObjectDisposedException>(() => stream.BorrowBuffer(out _));
        Assert.Throws<ObjectDisposedException>(() => cache.Get(0));
    }

    [Fact]
    public void IndexedTable_MaterializesSparseAndNonSequentialValuesWithoutChangingBorrowedText() {
        string[] expected = CreateIndexedValues(4099);
        using OpenXmlPooledPartStream stream = CreateStream(expected, declaredCount: "1");
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());
        Assert.Equal(expected.Length, cache.Count);
        Assert.True(cache.TryGetUtf8(expected.Length - 1, out ArraySegment<byte> last));

        foreach (int index in new[] { 4098, 2048, 17, 1024, 3072, 0, 4097, 2048, 0, 4098 }) {
            Assert.Equal(expected[index], cache.Get(index));
        }
        for (int index = expected.Length - 1; index >= 0; index--) {
            Assert.Equal(expected[index], cache.Get(index));
        }

        Assert.Null(cache.Get(expected.Length));
        Assert.Equal(expected[expected.Length - 1], Decode(last));
        Assert.Equal(expected.Length, cache.Count);
    }

    [Fact]
    public void IndexedTable_LongPlainTextKeepsWhitespaceAndBorrowedValues() {
        string mixed = new string(' ', 16 * 1024 - 1) + "_tail]]end";
        string preserved = new string(' ', 16 * 1024 + 1);
        using OpenXmlPooledPartStream stream = CreateStream(
            "<si><t>" + mixed + "</t></si><si><t xml:space=\"preserve\">" + preserved + "</t></si>");
        byte[] buffer = stream.BorrowBuffer(out _);
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());

        Assert.Equal(2, cache.Count);
        foreach ((int index, string expected) in new[] { (0, mixed), (1, preserved) }) {
            Assert.Equal(expected, cache.Get(index));
            Assert.True(cache.TryGetUtf8(index, out ArraySegment<byte> text));
            Assert.Same(buffer, text.Array);
            Assert.Equal(expected, Decode(text));
        }
    }

    [Theory]
    [InlineData('a', "_x0041_", "A")]
    [InlineData('a', "_x005F_x0041_", "_x0041_")]
    [InlineData('a', "_X0041_", "_X0041_")]
    [InlineData('a', "\u007f", "\u007f")]
    [InlineData('a', "\ufffd&#xE000;\r\n&#13;", "\ufffd\ue000\n\r")]
    [InlineData(' ', " ", " ")]
    public void IndexedTable_DecodesLongTextWithEscapesAndNonAsciiCharacters(char prefix, string suffix, string expectedSuffix) {
        string value = new string(prefix, 16 * 1024 - 1) + suffix;
        string expected = new string(prefix, 16 * 1024 - 1) + expectedSuffix;
        using OpenXmlPooledPartStream stream = CreateStream("<si><t>" + value + "</t></si>", declaredCount: "1");
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());

        Assert.Equal(expected, cache.Get(0));
        // Only text of nothing but whitespace is left to the XML reader, which releases the buffer.
        Assert.Equal(prefix != ' ', stream.CanRead);
        Assert.True(cache.TryGetUtf8(0, out ArraySegment<byte> text));
        Assert.Equal(expected, Decode(text));
    }

    [Theory]
    [InlineData("]]>")]
    [InlineData("\u0001")]
    [InlineData("\uffff")]
    [InlineData("&#xD800;")]
    [InlineData("&nbsp;")]
    public void IndexedTable_LongMalformedUnreferencedTailPreventsValueDelivery(string invalidText) {
        using OpenXmlPooledPartStream stream = CreateStream(
            "<si><t>ready</t></si><si><t>" + new string('a', 16 * 1024 - 1) + invalidText + "</t></si>");
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());

        Assert.Throws<XlsxTabularFastPathNotSupportedException>(() => cache.Get(0));
        Assert.False(stream.CanRead);
    }

    // The marks stand for a truncated character, an overlong form and an encoded surrogate.
    [Theory]
    [InlineData(new byte[] { 0xC5, (byte)'a', (byte)'a' })]
    [InlineData(new byte[] { 0xE0, 0x80, 0xAF })]
    [InlineData(new byte[] { 0xED, 0xA0, 0x80 })]
    public void IndexedTable_RejectsInvalidUtf8(byte[] invalid) {
        using OpenXmlPooledPartStream stream = CreateStream("<si><t>ready ą</t></si><si><t>ZZZ</t></si>");
        byte[] buffer = stream.BorrowBuffer(out _);
        Buffer.BlockCopy(invalid, 0, buffer, Array.IndexOf(buffer, (byte)'Z'), invalid.Length);
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());

        Assert.Throws<XlsxTabularFastPathNotSupportedException>(() => cache.Get(0));
    }

    [Fact]
    public void IndexedTable_RejectsPrefixReservedByXml() {
        using OpenXmlPooledPartStream stream = CreateStream("<xml:si><xml:t>ą</xml:t></xml:si>", declaredCount: "1", prefix: "xml:");
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());

        Assert.Throws<XlsxTabularFastPathNotSupportedException>(() => cache.Get(0));
    }

    [Theory]
    [InlineData("", "count=\"3\" uniqueCount=\"2\" xmlns=\"{0}\"")]
    [InlineData("", "uniqueCount=\"2\" xmlns=\"{0}\"")]
    [InlineData("", "uniqueCount=\"2\" xmlns=\"{0}\" count=\"3\"")]
    [InlineData("x:", "count=\"3\" uniqueCount=\"2\" xmlns:x=\"{0}\"")]
    public void IndexedTable_AcceptsTableAttributesInAnyOrder(string prefix, string attributes) {
        using OpenXmlPooledPartStream stream = CreateStreamWithAttributes(
            $"<{prefix}si><{prefix}t>first</{prefix}t></{prefix}si><{prefix}si><{prefix}t>second</{prefix}t></{prefix}si>", attributes, prefix);
        byte[] buffer = stream.BorrowBuffer(out _);
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());

        Assert.Equal(2, cache.Count);
        Assert.True(cache.TryGetUtf8(1, out ArraySegment<byte> second));
        // The XML reader would copy the text instead of using the part's bytes.
        Assert.Same(buffer, second.Array);
        Assert.Equal("second", Decode(second));
    }

    [Theory]
    [InlineData("", "count=\"1\" uniqueCount=\"1\"")]
    [InlineData("", "count=\"1\" xmlns=\"{0}\" count=\"1\"")]
    [InlineData("", "xmlns=\"{0}\" count=\"1\" xmlns=\"{0}\"")]
    [InlineData("", "count=\"1\" xmlns=\"{0}/other\"")]
    [InlineData("x:", "count=\"1\" xmlns=\"{0}\"")]
    public void IndexedTable_RejectsUnboundOrRepeatedTableAttributes(string prefix, string attributes) {
        using OpenXmlPooledPartStream stream = CreateStreamWithAttributes($"<{prefix}si><{prefix}t>text</{prefix}t></{prefix}si>", attributes, prefix);
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());

        Assert.Throws<XlsxTabularFastPathNotSupportedException>(() => cache.Get(0));
    }

    [Fact]
    public void IndexedTable_CountsCharactersNotBytesForLimits() {
        using OpenXmlPooledPartStream stream = CreateStream("<si><t>żółw</t></si><si><t>客户名称</t></si>");
        using SharedStringCache cache = SharedStringCache.Build(() => stream,
            new ExcelReaderOptions { MaxSharedStringItemCharacters = 4, MaxSharedStringCharacters = 8 });

        Assert.Equal(new[] { "żółw", "客户名称" }, new[] { cache.Get(0), cache.Get(1) });
    }

    [Theory]
    [InlineData("Items")]
    [InlineData("ItemCharacters")]
    [InlineData("AggregateCharacters")]
    public void IndexedTable_RejectsUnreferencedTextOverLimitsAndReleasesItsStream(string limit) {
        using OpenXmlPooledPartStream stream = CreateStream(
            "<si><t>first</t></si><si><t>unreferenced</t></si>");
        var options = new ExcelReaderOptions {
            MaxSharedStringItems = limit == "Items" ? 1 : 2,
            MaxSharedStringItemCharacters = limit == "ItemCharacters" ? 5 : 20,
            MaxSharedStringCharacters = limit == "AggregateCharacters" ? 5 : 20
        };
        using SharedStringCache cache = SharedStringCache.Build(() => stream, options);
        var error = Assert.Throws<OfficeLimitExceededException>(() => cache.EnsureLoaded());
        string limitName = limit == "Items" ? nameof(ExcelReaderOptions.MaxSharedStringItems) : limit == "ItemCharacters" ? nameof(ExcelReaderOptions.MaxSharedStringItemCharacters) : nameof(ExcelReaderOptions.MaxSharedStringCharacters);
        long maximum = limit == "Items" ? options.MaxSharedStringItems : limit == "ItemCharacters" ? options.MaxSharedStringItemCharacters : options.MaxSharedStringCharacters;
        Assert.Equal("excel", error.Owner); Assert.Equal(limitName, error.LimitName); Assert.Equal(maximum, error.Limit);
        Assert.False(stream.CanRead);
    }

    [Theory]
    [InlineData("<sz val=\"11\"val=\"12\"/>")]
    [InlineData("<sz val=\"11\" val=\"12\"/>")]
    [InlineData("<sz bad:val=\"11\"/>")]
    [InlineData("<sz val=\"1\u00011\"/>")]
    public void IndexedTable_LeavesMalformedRunPropertiesToTheXmlReader(string property) {
        using OpenXmlPooledPartStream stream = CreateStream(
            "<si><t>first</t></si><si><r><rPr>" + property + "</rPr><t>unreferenced</t></r></si>");
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());
        Assert.Throws<XlsxTabularFastPathNotSupportedException>(() => cache.EnsureLoaded());
    }

    [Fact]
    public void IndexedTable_AppliesTheItemCharacterLimitToJoinedRichTextRuns() {
        using OpenXmlPooledPartStream stream = CreateStream(
            "<si><t>first</t></si><si><r><t>abc</t></r><r><t>def</t></r></si>");
        using SharedStringCache cache = SharedStringCache.Build(() => stream,
            new ExcelReaderOptions { MaxSharedStringItemCharacters = 5 });
        var error = Assert.Throws<OfficeLimitExceededException>(() => cache.EnsureLoaded());
        Assert.Equal(nameof(ExcelReaderOptions.MaxSharedStringItemCharacters), error.LimitName);
        Assert.False(stream.CanRead);
    }

    [Fact]
    public void IndexedTable_CanceledInitializationReleasesTheOpenedStream() {
        using var cancellation = new CancellationTokenSource();
        using OpenXmlPooledPartStream stream = CreateStream("<si><t>first</t></si>");
        using SharedStringCache cache = SharedStringCache.Build(() => {
            cancellation.Cancel();
            return stream;
        }, new ExcelReaderOptions { CancellationToken = cancellation.Token });

        Assert.Throws<OperationCanceledException>(() => cache.EnsureLoaded());
        Assert.False(stream.CanRead);
    }

    [Fact]
    public void IndexedTable_DisposalBeforeInitializationDoesNotOpenThePart() {
        int opens = 0;
        using SharedStringCache cache = SharedStringCache.Build(() => {
            opens++;
            return CreateStream("<si><t>first</t></si>");
        }, new ExcelReaderOptions());
        cache.Dispose();
        Assert.Throws<ObjectDisposedException>(() => cache.EnsureLoaded());
        Assert.Equal(0, opens);
    }

    [Fact]
    public void IndexedTable_ConcurrentStringAndUtf8GettersKeepCanonicalValuesIndependent() {
        string[] expected = CreateIndexedValues(4099);
        using OpenXmlPooledPartStream stream = CreateStream(expected);
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());
        Assert.True(cache.TryGetUtf8(0, out ArraySegment<byte> first));
        Parallel.For(0, expected.Length * 3, iteration => {
            int index = expected.Length - 1 - iteration % expected.Length;
            Assert.Equal(expected[index], cache.Get(index));
            Assert.True(cache.TryGetUtf8(index, out ArraySegment<byte> borrowed));
            Assert.Equal(expected[index], Decode(borrowed));
        });
        Assert.Equal(expected[0], Decode(first));
        Assert.Equal(new[] { 2048 }, cache.FindIndexesContaining(expected[2048], StringComparison.Ordinal));
    }

    [Fact]
    public void IndexedTable_JoinsRichTextRunsAndSkipsPhoneticRuns() {
        const string runs =
            "<si><r><rPr><b/><sz val=\"11\"/><rFont val=\"Calibri\"/></rPr><t>single</t></r></si>" +
            "<si><r><rPr><i /><color rgb=\"FF000000\" /></rPr><t xml:space=\"preserve\">two </t></r><r><t>runs</t></r></si>" +
            "<si><t>plain</t></si>" +
            "<si><r><t>a</t></r><r><rPr><u val='single'/></rPr><t>b</t></r><r><t xml:space=\"preserve\"> c</t></r></si>";
        using OpenXmlPooledPartStream stream = CreateStream(runs, declaredCount: "4");
        byte[] buffer = stream.BorrowBuffer(out _);
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());

        Assert.Equal(new[] { "single", "two runs", "plain", "ab c" }, Enumerable.Range(0, 4).Select(cache.Get).ToArray());
        Assert.True(cache.TryGetUtf8(0, out ArraySegment<byte> single));
        Assert.Same(buffer, single.Array);
        Assert.True(cache.TryGetUtf8(3, out ArraySegment<byte> joined));
        Assert.Equal("ab c", Decode(joined));

        using OpenXmlPooledPartStream phonetic = CreateStream(
            runs + "<si><r><t>kanji</t></r><rPh sb=\"0\" eb=\"1\"><t>reading</t></rPh></si>", declaredCount: "5");
        byte[] phoneticBuffer = phonetic.BorrowBuffer(out _);
        using SharedStringCache read = SharedStringCache.Build(() => phonetic, new ExcelReaderOptions());
        Assert.Equal(new[] { "single", "two runs", "plain", "ab c", "kanji" }, Enumerable.Range(0, 5).Select(read.Get).ToArray());
        Assert.True(read.TryGetUtf8(0, out ArraySegment<byte> copied));
        Assert.Same(phoneticBuffer, copied.Array);
    }

    [Theory]
    [InlineData("<si><r><t/></r></si>")]
    [InlineData("<si><r><t/></r><r><t/></r></si>")]
    [InlineData("<si><r><t></t></r><r><t></t></r></si>")]
    public void IndexedTable_ReadsEmptyRichText(string item) {
        using OpenXmlPooledPartStream stream = CreateStream(item + "<si><t>plain</t></si>");
        using SharedStringCache cache = SharedStringCache.Build(() => stream, new ExcelReaderOptions());
        Assert.Equal(string.Empty, cache.Get(0));
        Assert.True(cache.TryGetUtf8(0, out ArraySegment<byte> text));
        Assert.Equal(0, text.Count);
        Assert.Equal("plain", cache.Get(1));
    }

    private static string[] CreateIndexedValues(int count) {
        string[] values = Enumerable.Range(0, count)
            .Select(index => "item-" + index.ToString(CultureInfo.InvariantCulture)).ToArray();
        values[count - 2] = string.Empty;
        values[count - 1] = " preserved ";
        return values;
    }

    private static OpenXmlPooledPartStream CreateStream(string[] values, string? declaredCount = null) {
        var items = new StringBuilder();
        foreach (string value in values) {
            items.Append("<si><t xml:space=\"preserve\">").Append(value).Append("</t></si>");
        }
        return CreateStream(items.ToString(), declaredCount ?? values.Length.ToString(CultureInfo.InvariantCulture));
    }

    private static OpenXmlPooledPartStream CreateStream(string items, string declaredCount = "2", string prefix = "") =>
        CreateStreamWithAttributes(items, "xmlns" + (prefix.Length == 0 ? "" : ":" + prefix.TrimEnd(':')) +
            "=\"{0}\" count=\"" + declaredCount + "\" uniqueCount=\"" + declaredCount + "\"", prefix);

    /// <summary>Creates a table whose root has the given attributes; {0} stands for the SpreadsheetML namespace.</summary>
    private static OpenXmlPooledPartStream CreateStreamWithAttributes(string items, string attributes, string prefix) {
        byte[] bytes = Encoding.UTF8.GetBytes(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<" + prefix + "sst " + attributes.Replace("{0}", "http://schemas.openxmlformats.org/spreadsheetml/2006/main") +
            ">" + items + "</" + prefix + "sst>");
        byte[] buffer = ArrayPool<byte>.Shared.Rent(bytes.Length);
        Buffer.BlockCopy(bytes, 0, buffer, 0, bytes.Length);
        return new OpenXmlPooledPartStream(buffer, bytes.Length);
    }

    private static string Decode(ArraySegment<byte> text) =>
        Encoding.UTF8.GetString(text.Array!, text.Offset, text.Count);
}
