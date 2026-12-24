using OfficeIMO.Json;
using OfficeIMO.Tests;
using Xunit;

namespace OfficeIMO.Json.Tests;

// JsonData.Parse against JSONTestSuite (Sources/OfficeIMO.TestAssets/Json/JSONTestSuite): accept cases parse, reject cases
// throw FormatException, and implementation-defined cases neither crash nor hang.
public class JsonDataParseTests {
    private static string Directory => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Json", "JSONTestSuite", "test_parsing");

    public static TheoryData<string> Cases() {
        var data = new TheoryData<string>();
        foreach (string path in System.IO.Directory.GetFiles(Directory, "*.json").OrderBy(p => p, StringComparer.Ordinal)) data.Add(Path.GetFileName(path));
        return data;
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void AcceptsValidAndRejectsInvalidJson(string name) {
        byte[] bytes = File.ReadAllBytes(Path.Combine(Directory, name));
        string text;
        try {
            text = new System.Text.UTF8Encoding(false, throwOnInvalidBytes: true).GetString(bytes);
        } catch (System.Text.DecoderFallbackException) {
            // Invalid UTF-8 never reaches the parser, which reads decoded text.
            Assert.False(name.StartsWith("y_", StringComparison.Ordinal), name);
            return;
        }
        Exception? failure = Record.Exception(() => JsonData.Parse(text));
        if (failure is not null) Assert.IsType<FormatException>(failure);
        if (name.StartsWith("y_", StringComparison.Ordinal)) Assert.Null(failure);
        if (name.StartsWith("n_", StringComparison.Ordinal)) Assert.NotNull(failure);
    }

    [Fact]
    public void NumbersStayExactBeyondDoublePrecision() {
        JsonData big = JsonData.Parse("[12345678901234567890123456789012345678901, 0.1, 1e400, 1.0]");

        Assert.Equal("[12345678901234567890123456789012345678901,0.1,1e+400,1]", big.ToString());
        Assert.True(big.Items[0].IsInteger);
        Assert.True(big.Items[3].IsInteger);
        Assert.True(big.Items[1].TryGetDecimal(out decimal tenth));
        Assert.Equal(0.1m, tenth);
        Assert.False(big.Items[2].TryGetDecimal(out _));
        Assert.True(JsonData.DeepEquals(JsonData.Parse("{\"a\":[1.50]}"), JsonData.Parse("{ \"a\" : [ 15e-1 ] }")));
    }

    [Fact]
    public void LeadingExponentZerosDoNotCountTowardTheValueLimit() {
        JsonData values = JsonData.Parse("[123456789012345678901234567890.12e+00000000002, -625e-00000000003, 7.5E-00000000000]");

        Assert.Equal("[12345678901234567890123456789012,-0.625,7.5]", values.ToString());
        Assert.Equal(-0.625, values.Items[1].GetDouble());
        Assert.Equal(7.5, values.Items[2].GetDouble());
        Assert.Throws<FormatException>(() => JsonData.Parse("1e+00000000001000000000"));
    }

    [Fact]
    public void JsonStringsRequireCompleteUnicodeSurrogatePairs() {
        const string expected = "\U0001F642";
        Assert.Equal(expected, JsonData.Parse("\"" + expected + "\"").GetString());
        Assert.Equal(expected, JsonData.Parse("\"\\uD83D\\uDE42\"").GetString());

        FormatException valueError = Assert.Throws<FormatException>(() => JsonData.Parse("\"\\uD83D\""));
        Assert.Contains("unpaired surrogate", valueError.Message, StringComparison.Ordinal);

        FormatException keyError = Assert.Throws<FormatException>(() => JsonData.Parse("{\"" + (char)0xDE42 + "\":1}"));
        Assert.Contains("unpaired surrogate", keyError.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ValuesRecordTheirLineAndColumn() {
        JsonData data = JsonData.Parse("{\n  \"a\": [1,\n    true]\n}");

        JsonData flag = data.Properties[0].Value.Items[1];
        Assert.Equal((3, 5), (flag.Line, flag.Column));
        FormatException error = Assert.Throws<FormatException>(() => JsonData.Parse("{\n  \"a\": tru }"));
        Assert.Contains("line 2", error.Message, StringComparison.Ordinal);
    }

    // Small numbers are stored differently from long ones, so equal values must still meet at the boundary.
    [Theory]
    [InlineData("1", "1.0")]
    [InlineData("1200", "1.2e3")]
    [InlineData("0.5", "5000e-4")]
    [InlineData("0", "-0.0")]
    [InlineData("999999999999999999", "999999999999999999.0")]
    [InlineData("1000000000000000000", "1e18")]
    [InlineData("0.0000000000000000000001", "1e-22")]
    [InlineData("0.00000000000000000000001", "1e-23")]
    public void EqualNumbersAreEqualHoweverTheyAreWritten(string left, string right) {
        JsonData pair = JsonData.Parse("[" + left + "," + right + "]");

        Assert.True(JsonData.DeepEquals(pair.Items[0], pair.Items[1]));
        Assert.False(JsonSchema.Parse("{\"uniqueItems\":true}").IsValid(pair));
    }

    [Theory]
    [InlineData(4)]
    [InlineData(40)]
    public void RepeatedNamesKeepTheirFirstPositionAndLastValue(int names) {
        string Members(int offset) => string.Join(",", Enumerable.Range(0, names).Select(i => "\"n" + i + "\":" + (i + offset)));

        JsonData data = JsonData.Parse("{" + Members(0) + "," + Members(100) + "}");

        Assert.Equal("{" + Members(100) + "}", data.ToString());
    }

    [Theory]
    [InlineData("-120", "-120")]
    [InlineData("0.05", "0.05")]
    [InlineData("-12.340", "-12.34")]
    [InlineData("0.000001", "0.000001")]
    [InlineData("0.0000001", "1e-7")]
    [InlineData("999999999999999999", "999999999999999999")]
    public void NumbersAreWrittenWithoutNeedlessDigits(string json, string expected) => Assert.Equal(expected, JsonData.Parse(json).ToString());

    [Fact]
    public void LongTextIsWrittenWithItsEscapes() {
        // Longer than the buffer the text is collected in, with escapes on both sides of its end.
        string value = string.Concat(Enumerable.Repeat("plain text \"quoted\" \\ \u0001\r\n\t \uD83D\uDE00 ", 400)) + new string('x', 10000);

        string json = JsonData.CreateString(value).ToString();

        using System.Text.Json.JsonDocument reference = System.Text.Json.JsonDocument.Parse(json);
        Assert.Equal(value, reference.RootElement.GetString());
        Assert.Equal(value, JsonData.Parse(json).GetString());
        // A preview is the start of the same text, with and without escapes.
        Assert.Equal(json.Substring(0, 77) + "...", JsonData.CreateString(value).ToString(80));
        Assert.Equal("\"" + new string('x', 76) + "...", JsonData.CreateString(new string('x', 10000)).ToString(80));
    }

    [Fact]
    public void DoublesKeepTheShortestRoundTripText() {
        // .NET Framework's "R" writes 17 digits for this value.
        Assert.Equal("0.4694715627858908", JsonData.CreateNumber(0.4694715627858908D).ToString());
    }

    [Theory]
    [InlineData("null")]
    [InlineData("true")]
    [InlineData("12.5")]
    [InlineData("123456789012345678901234567890")]
    [InlineData("\"text\"")]
    [InlineData("[]")]
    [InlineData("[1,\"a\"]")]
    [InlineData("{}")]
    [InlineData("{\"a\":1}")]
    [InlineData("{\"a\":1,\"b\":2,\"c\":3,\"d\":4,\"e\":5,\"f\":6,\"g\":7,\"h\":8,\"i\":9}")]
    public void ValuesKeepTheirSourceNodeBesideTheirContent(string json) {
        JsonData plain = JsonData.Parse(json);
        var location = new JsonDataLocation(3, 4, new object());
        JsonData sourced = plain.Kind switch {
            JsonDataKind.Null => JsonData.CreateNull(location),
            JsonDataKind.Boolean => JsonData.CreateBoolean(plain.GetBoolean(), location),
            JsonDataKind.Number => JsonData.ParseNumber(json, location),
            JsonDataKind.String => JsonData.CreateString(plain.GetString(), location),
            JsonDataKind.Array => JsonData.CreateArray(plain.Items, location),
            _ => JsonData.CreateObject(plain.Properties, location)
        };

        Assert.Null(plain.Source);
        Assert.Same(location.Source, sourced.Source);
        Assert.Equal(json, sourced.ToString());
        Assert.True(JsonData.DeepEquals(plain, sourced));
        Assert.Equal(plain.Properties.Select(property => property.Key), sourced.Properties.Where(property => sourced.TryGetProperty(property.Key, out _)).Select(property => property.Key));
        Assert.False(sourced.Items is JsonData[] || plain.Items is JsonData[]);
    }
}
