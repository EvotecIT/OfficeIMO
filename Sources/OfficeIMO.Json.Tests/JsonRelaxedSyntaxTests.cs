using OfficeIMO.Json;
using Xunit;

namespace OfficeIMO.Json.Tests;

// JSON with comments and JSON5 1.0.0 (https://spec.json5.org): each rule once, with what stays refused and where.
public class JsonRelaxedSyntaxTests {
    [Theory]
    [InlineData("// first\n{ /* a */ \"a\" /* : */ : 1, // one\r\n \"b\": [1, 2, /**/ ], }\n// last", "{\"a\":1,\"b\":[1,2]}")]
    [InlineData("[\"// text\", \"/* text */\"]", "[\"// text\",\"/* text */\"]")]
    [InlineData("/* a * / ** */ null", "null")]
    [InlineData("{/**/\"a\"/**/:/**/[/**/]/**/,/**/\"b\"/**/:/**/{/**/}/**/,/**/}/**/", "{\"a\":[],\"b\":{}}")]
    public void CommentsAndTrailingCommasAreReadInBothRelaxedSyntaxes(string text, string expected) {
        Assert.Equal(expected, JsonData.Parse(text, JsonSyntax.Comments).ToString());
        Assert.Equal(expected, JsonData.Parse(text, JsonSyntax.Json5).ToString());
    }

    [Theory]
    // Objects: names with single quotes or none, reserved words, other scripts and escapes.
    [InlineData("{a: 1, 'b c': 2, \"d\": 3, $_1: 4, null: 5, żółć: 6, \\u0061b: 7, NaN: 8}", "{\"a\":1,\"b c\":2,\"d\":3,\"$_1\":4,\"null\":5,\"żółć\":6,\"ab\":7,\"NaN\":8}")]
    // Strings: single quotes, the other quote as it is, escapes and continued lines.
    [InlineData("['say \"hi\"', \"it's\", '\\'']", "[\"say \\\"hi\\\"\",\"it's\",\"'\"]")]
    [InlineData("['\\x41\\u0042\\q\\/\\n', 'one \\\ntwo \\\r\nthree \\\u2028four']", "[\"AB" + "q/\\n\",\"one two three four\"]")]
    // Numbers: signs, a point at either end and hexadecimal digits.
    [InlineData("[+1, -2, .5, 5., -.25, 5.e2, 0x1F, -0XfF, 0xFFFFFFFFFFFFFFFFFFFF]", "[1,-2,0.5,5,-0.25,500,31,-255,1208925819614629174706175]")]
    // White space: tabs, form feeds, no-break and other Unicode spaces, and a byte-order mark inside the text.
    [InlineData("[\v1,\f2,\u00A03,\u20034,\uFEFF5,\u20286,\u20297]", "[1,2,3,4,5,6,7]")]
    public void Json5AddsNamesStringsNumbersAndWhiteSpace(string text, string expected) {
        Assert.True(JsonData.DeepEquals(JsonData.Parse(expected), JsonData.Parse(text, JsonSyntax.Json5)), JsonData.Parse(text, JsonSyntax.Json5).ToString());
        Assert.Throws<FormatException>(() => JsonData.Parse(text, JsonSyntax.Comments));
    }

    [Fact]
    public void Json5EscapesForControlCharactersAreRead() =>
        Assert.Equal("\b\f\n\r\t\v\0\u2028", JsonData.Parse("'\\b\\f\\n\\r\\t\\v\\0\u2028'", JsonSyntax.Json5).GetString());

    [Theory]
    [InlineData(JsonSyntax.Comments, "{\n  // a\n  a: 1}", 3, 3)]
    [InlineData(JsonSyntax.Comments, "[1,\n 2,,]", 2, 4)]
    [InlineData(JsonSyntax.Comments, "[,]", 1, 2)]
    [InlineData(JsonSyntax.Comments, "[1,\n  /* open\n ]", 2, 3)]
    [InlineData(JsonSyntax.Comments, "[1 / 2]", 1, 4)]
    [InlineData(JsonSyntax.Comments, "# no\n1", 1, 1)]
    [InlineData(JsonSyntax.Comments, "{,}", 1, 2)]
    [InlineData(JsonSyntax.Comments, "1 /**/ 2", 1, 8)]
    [InlineData(JsonSyntax.Comments, "{\"a\"/**/1}", 1, 9)]
    [InlineData(JsonSyntax.Json5, "[\n 1,\n -Infinity]", 3, 2)]
    [InlineData(JsonSyntax.Json5, "{a: NaN}", 1, 5)]
    [InlineData(JsonSyntax.Json5, "{1a: 1}", 1, 2)]
    [InlineData(JsonSyntax.Json5, "[010]", 1, 3)]
    [InlineData(JsonSyntax.Json5, "[.]", 1, 3)]
    [InlineData(JsonSyntax.Json5, "[0x]", 1, 4)]
    [InlineData(JsonSyntax.Json5, "['a\nb']", 1, 4)]
    [InlineData(JsonSyntax.Json5, "['\\1']", 1, 4)]
    [InlineData(JsonSyntax.Json5, "['a \\\n b', oops]", 2, 6)]
    [InlineData(JsonSyntax.Json5, "['a\u2028b\u2029\\u2028', oops]", 3, 10)]
    [InlineData(JsonSyntax.Json5, "/* a\r\n b */ [\u2028 oops]", 3, 2)]
    public void InvalidTextIsRefusedAtItsLineAndColumn(JsonSyntax syntax, string text, int line, int column) {
        FormatException error = Assert.Throws<FormatException>(() => JsonData.Parse(text, syntax));

        Assert.Contains("line " + line + ", column " + column, error.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("[1,]")]
    [InlineData("{\"a\":1,}")]
    [InlineData("// a\n1")]
    [InlineData("1 /* a */")]
    [InlineData("{a:1}")]
    [InlineData("'a'")]
    [InlineData("+1")]
    [InlineData("0x1")]
    [InlineData("[\u00A01]")]
    public void StrictStaysTheDefault(string text) {
        FormatException implicitError = Assert.Throws<FormatException>(() => JsonData.Parse(text));
        FormatException explicitError = Assert.Throws<FormatException>(() => JsonData.Parse(text, JsonSyntax.Strict));

        Assert.Equal(implicitError.Message, explicitError.Message);
        JsonData.Parse(text, JsonSyntax.Json5);
    }

    [Theory]
    [InlineData(JsonSyntax.Comments)]
    [InlineData(JsonSyntax.Json5)]
    public void RelaxedSyntaxesKeepTheDepthLimit(JsonSyntax syntax) {
        string text = string.Concat(Enumerable.Repeat("[/**/", 512)) + "1" + new string(']', 512);

        JsonData.Parse(text, syntax);
        Assert.Contains("512 levels", Assert.Throws<FormatException>(() => JsonData.Parse("[" + text + "]", syntax)).Message, StringComparison.Ordinal);
    }

    [Fact]
    public void HexadecimalNumbersHaveALengthLimit() {
        Assert.True(JsonData.Parse("0x000" + new string('F', 1024), JsonSyntax.Json5).IsInteger);
        FormatException error = Assert.Throws<FormatException>(() => JsonData.Parse("0x" + new string('F', 1025), JsonSyntax.Json5));
        Assert.Contains("1024 digits", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AnUnknownSyntaxIsRefused() =>
        Assert.Throws<ArgumentOutOfRangeException>(() => JsonData.Parse("1", (JsonSyntax)3));
}
