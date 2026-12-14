using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfIndirectObjectSerializationTests {
    [Theory]
    [InlineData(0, "")]
    [InlineData(0, "\n")]
    [InlineData(0, "\r\n")]
    [InlineData(1, "")]
    [InlineData(1, "\n")]
    [InlineData(1, "\r\n")]
    [InlineData(2, "")]
    [InlineData(2, "\n")]
    [InlineData(2, "\r\n")]
    public void IndirectObjectsKeepTheirBodyAndPlaceEndKeywordAfterEol(int route, string ending) {
        const string function = "<< /FunctionType 2 /Domain [0 1] /C0 [0 0 0] /C1 [1 1 1] /N 1 >>";
        byte[] body = PdfEncoding.Latin1GetBytes(function + ending);
        int generation = route == 1 ? 7 : 0;

        byte[] serialized = route switch {
            0 => PdfObjectBytes.WrapIndirectObject(42, body),
            1 => PdfObjectBytes.WrapIndirectObject(42, generation, body),
            _ => PdfObjectBytes.WrapIndirectObjectCancellable(42, body, CancellationToken.None)
        };

        Assert.Equal("42 " + generation + " obj\n" + function + (ending.Length == 0 ? "\n" : ending) + "endobj\n",
            PdfEncoding.Latin1GetString(serialized));
        Assert.Equal(PdfEncoding.Latin1GetBytes(function + ending), body);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ParsedByteStringsPreserveAllBytesAndTheirSerializedLimit(bool hexadecimal) {
        byte[] bytes = Enumerable.Range(0, 256).Select(value => (byte)value).ToArray();
        var tokenBuilder = new StringBuilder();
        if (hexadecimal) PdfSyntaxEscaper.AppendHexStringCancellable(tokenBuilder, bytes, CancellationToken.None);
        else PdfSyntaxEscaper.AppendLiteralBytesCancellable(tokenBuilder, bytes, CancellationToken.None);
        byte[] source = PdfEncoding.Latin1GetBytes("%PDF-1.7\n1 0 obj\n" + tokenBuilder + "\nendobj\n%%EOF\n");
        var value = Assert.IsType<PdfStringObj>(Assert.Single(PdfSyntax.ParseObjects(source).Map).Value.Value);
        var context = new PdfPageExtractor.SerializationContext(
            new Dictionary<int, int>(), 0, new Dictionary<int, Dictionary<string, PdfObject>>());
        byte[] serialized = PdfPageExtractor.SerializeObject(value, context);
        string literal = PdfEncoding.Latin1GetString(serialized).TrimEnd('\n');
        Assert.Equal(bytes, PdfStringParser.ParseLiteralToBytes(literal.Substring(1, literal.Length - 2)));
        PdfPageExtractor.EnsureSerializedObjectWithinLimit(value, context, serialized.LongLength);
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageExtractor.EnsureSerializedObjectWithinLimit(value, context, serialized.LongLength - 1)).LimitName);
    }

    [Theory]
    [InlineData("’€™")]
    [InlineData("\u00A0\u00AD")]
    [InlineData("þÿ")]
    public void TextStringSerializedLimitsMatchActualEncoding(string text) {
        var value = new PdfStringObj(text, useTextStringEncoding: true);
        var context = new PdfPageExtractor.SerializationContext(
            new Dictionary<int, int>(), 0, new Dictionary<int, Dictionary<string, PdfObject>>());
        byte[] serialized = PdfPageExtractor.SerializeObject(value, context);
        Assert.Equal(text, PdfTextString.DecodeHex(PdfEncoding.Latin1GetString(serialized).Trim().Trim('<', '>')));
        PdfPageExtractor.EnsureSerializedObjectWithinLimit(value, context, serialized.LongLength);
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageExtractor.EnsureSerializedObjectWithinLimit(value, context, serialized.LongLength - 1)).LimitName);
    }

    [Fact]
    public void RetainedNonStreamObjectKeepsItsIndirectBytes() {
        var context = new PdfPageExtractor.SerializationContext(
            new Dictionary<int, int>(),
            pagesObjectId: 0,
            new Dictionary<int, Dictionary<string, PdfObject>>());
        var value = new PdfStringObj(new string('x', 131072));
        byte[] expected = PdfPageExtractor.WrapObject(4, PdfPageExtractor.SerializeObject(value, context));

        byte[] direct = PdfPageExtractor.SerializeIndirectObject(4, value, context);
        PdfSerializedObject assembled = PdfPageExtractor.SerializeIndirectObjectForAssembly(4, value, context);
        using var output = new MemoryStream();
        assembled.CopyTo(output, null, CancellationToken.None);

        Assert.Equal(expected, direct);
        Assert.Equal(expected, output.ToArray());
    }

    [Fact]
    public void StringSerializationPreservesLiteralUnicodeAndRawBytes() {
        var numberMap = new Dictionary<int, int>();
        var materializedPageValues = new Dictionary<int, Dictionary<string, PdfObject>>();
        var normal = new PdfPageExtractor.SerializationContext(numberMap, 0, materializedPageValues);
        var raw = new PdfPageExtractor.SerializationContext(numberMap, 0, materializedPageValues, preserveRawStringBytes: true);

        Assert.Equal("(A\\(B\\)\\\\C)\n", PdfEncoding.Latin1GetString(
            PdfPageExtractor.SerializeObject(new PdfStringObj(@"A(B)\C"), normal)));
        Assert.Equal("<FEFF03BB>\n", PdfEncoding.Latin1GetString(
            PdfPageExtractor.SerializeObject(new PdfStringObj("λ", useTextStringEncoding: true), normal)));
        Assert.Equal("<000AFF>\n", PdfEncoding.Latin1GetString(
            PdfPageExtractor.SerializeObject(new PdfStringObj(new byte[] { 0, 10, 255 }), raw)));
    }

    [Fact]
    public void ObjectSerializationEscapesDictionaryKeysAndNamesWithoutChangingBytes() {
        var context = new PdfPageExtractor.SerializationContext(
            new Dictionary<int, int>(),
            pagesObjectId: 0,
            new Dictionary<int, Dictionary<string, PdfObject>>());
        var dictionary = new PdfDictionary();
        dictionary.Items["Ordinary"] = new PdfName("Value");
        dictionary.Items["Space Key"] = new PdfName("Hash#Value");
        dictionary.Items["Unicode\u0141"] = new PdfName("Slash/Value");
        dictionary.Items["Emoji\U0001F600"] = new PdfName("Caf\u00E9");
        dictionary.Items["Integer"] = new PdfNumber(-42);
        dictionary.Items["Real"] = new PdfNumber(1.23456);
        dictionary.Items["Reference"] = new PdfReference(7, 0);
        context.NumberMap[7] = 42;

        byte[] serialized = PdfPageExtractor.SerializeObject(dictionary, context);

        Assert.Equal(
            "<< /Ordinary /Value /Space#20Key /Hash#23Value /Unicode#C5#81 /Slash#2FValue /Emoji#F0#9F#98#80 /Caf#C3#A9 /Integer -42 /Real 1.23456 /Reference 42 0 R >>\n",
            PdfEncoding.Latin1GetString(serialized));
        Assert.Equal("Unicode\u0141", PdfSyntax.DecodeName("Unicode#C5#81"));
        Assert.Equal("Emoji\U0001F600", PdfSyntax.DecodeName("Emoji#F0#9F#98#80"));
        Assert.Equal("Latin\u00E9", PdfSyntax.DecodeName("Latin#E9"));
        PdfPageExtractor.EnsureSerializedObjectWithinLimit(dictionary, context, serialized.LongLength);
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() =>
            PdfPageExtractor.EnsureSerializedObjectWithinLimit(dictionary, context, serialized.LongLength - 1L)).LimitName);
    }

    [Fact]
    public void DirectStreamSerializationPreservesIndirectObjectBytes() {
        var sourceObjects = new Dictionary<int, PdfIndirectObject> {
            [7] = new PdfIndirectObject(7, 1, new PdfName("Example"))
        };
        var numberMap = new Dictionary<int, int> { [7] = 2 };
        var context = new PdfPageExtractor.SerializationContext(
            numberMap,
            pagesObjectId: 0,
            new Dictionary<int, Dictionary<string, PdfObject>>(),
            sourceObjects);
        var dictionary = new PdfDictionary();
        dictionary.Items["Type"] = new PdfName("XObject");
        dictionary.Items["Length"] = new PdfNumber(1);
        dictionary.Items["Related"] = new PdfReference(7, 1);
        var stream = new PdfStream(dictionary, new byte[] { 0, 10, 13, 37, 128, 255 });

        byte[] expected = PdfPageExtractor.WrapObject(4, PdfPageExtractor.SerializeObject(stream, context));
        byte[] actual = PdfPageExtractor.SerializeIndirectObject(4, stream, context);

        Assert.Equal(expected, actual);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(81937)]
    public void SegmentedStreamAssemblyMatchesBufferedAssemblyExactly(int payloadLength) {
        var numberMap = new Dictionary<int, int>();
        var context = new PdfPageExtractor.SerializationContext(
            numberMap,
            pagesObjectId: 0,
            new Dictionary<int, Dictionary<string, PdfObject>>());
        var dictionary = new PdfDictionary();
        dictionary.Items["Type"] = new PdfName("Catalog");
        dictionary.Items["Length"] = new PdfNumber(1);
        var ownedSource = new byte[payloadLength + 2];
        for (int index = 0; index < payloadLength; index++) {
            ownedSource[index + 1] = (byte)(index * 31);
        }
        PdfStream stream = PdfStream.FromOwnedSource(dictionary, ownedSource, 1, payloadLength);

        byte[] bufferedObject = PdfPageExtractor.SerializeIndirectObject(1, stream, context);
        PdfSerializedObject segmentedObject = PdfPageExtractor.SerializeIndirectObjectForAssembly(1, stream, context);
        byte[] secondObject = PdfPageExtractor.WrapObject(2, PdfEncoding.Latin1GetBytes("<< /Type /Example >>\n"));

        byte[] bufferedFile = PdfFileAssembler.Assemble(new[] { bufferedObject, secondObject }, 1, 0);
        using var cancellation = new CancellationTokenSource();
        byte[] segmentedFile = PdfFileAssembler.Assemble(
            new[] { segmentedObject, PdfSerializedObject.FromBytes(secondObject) },
            1,
            0,
            cancellationToken: cancellation.Token);

        Assert.Equal(bufferedObject.LongLength, segmentedObject.Length);
        Assert.Equal(bufferedFile.LongLength, PdfFileAssembler.GetAssembledLength(
            new[] { segmentedObject, PdfSerializedObject.FromBytes(secondObject) },
            1,
            0));
        Assert.Equal(bufferedFile, segmentedFile);
    }
}
