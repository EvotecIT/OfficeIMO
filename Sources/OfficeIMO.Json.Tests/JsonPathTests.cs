using OfficeIMO.Json;
using Xunit;

namespace OfficeIMO.Json.Tests;

/// <summary>Checks queries against the examples and rules of RFC 9535.</summary>
public sealed class JsonPathTests {
    private const string Store = """
        {"store":{"book":[
          {"category":"reference","author":"Nigel Rees","title":"Sayings of the Century","price":8.95},
          {"category":"fiction","author":"Evelyn Waugh","title":"Sword of Honour","price":12.99},
          {"category":"fiction","author":"Herman Melville","title":"Moby Dick","isbn":"0-553-21311-3","price":8.99},
          {"category":"fiction","author":"J. R. R. Tolkien","title":"The Lord of the Rings","isbn":"0-395-19395-8","price":22.99}],
          "bicycle":{"color":"red","price":399}}}
        """;

    private const string Filters = """
        {"a":[3,5,1,2,4,6,{"b":"j"},{"b":"k"},{"b":{}},{"b":"kilo"}],"o":{"p":1,"q":2,"r":3,"s":5,"t":{"u":6}},"e":"f"}
        """;

    private const string Comparisons = """{"obj":{"x":"y"},"arr":[2,3]}""";

    private static string Paths(string json, string query) => string.Join(" ", JsonPath.Parse(query).Select(JsonData.Parse(json)).Select(match => match.Path));

    [Theory]
    [InlineData("$.store.book[*].author", "$['store']['book'][0]['author'] $['store']['book'][1]['author'] $['store']['book'][2]['author'] $['store']['book'][3]['author']")]
    [InlineData("$..author", "$['store']['book'][0]['author'] $['store']['book'][1]['author'] $['store']['book'][2]['author'] $['store']['book'][3]['author']")]
    [InlineData("$.store.*", "$['store']['book'] $['store']['bicycle']")]
    [InlineData("$..book[2].publisher", "")]
    [InlineData("$..book[-1]", "$['store']['book'][3]")]
    [InlineData("$..book[0,1]", "$['store']['book'][0] $['store']['book'][1]")]
    [InlineData("$..book[:2]", "$['store']['book'][0] $['store']['book'][1]")]
    [InlineData("$..book[?@.isbn]", "$['store']['book'][2] $['store']['book'][3]")]
    [InlineData("$..book[?@.price<10]", "$['store']['book'][0] $['store']['book'][2]")]
    [InlineData("$ .store [ 'bicycle' ] [\"color\"]", "$['store']['bicycle']['color']")]
    public void SelectsTheBookstoreExamples(string query, string expected) => Assert.Equal(expected, Paths(Store, query));

    [Theory]
    [InlineData("[1:3]", "1 2")]
    [InlineData("[5:]", "5 6")]
    [InlineData("[1:5:2]", "1 3")]
    [InlineData("[5:1:-2]", "5 3")]
    [InlineData("[::-1]", "6 5 4 3 2 1 0")]
    [InlineData("[-2 : ]", "5 6")]
    [InlineData("[::0]", "")]
    [InlineData("[-100:100:3]", "0 3 6")]
    [InlineData("[9007199254740991:-9007199254740991:-9007199254740991]", "6")]
    [InlineData("[0,0]", "0 0")]
    [InlineData("[7]", "")]
    [InlineData("[-8]", "")]
    public void SelectsIndexesAndSlices(string selector, string expected) =>
        Assert.Equal(expected, string.Join(" ", JsonPath.Parse("$" + selector).Select(JsonData.Parse("[0,1,2,3,4,5,6]")).Select(match => match.Value.ToString())));

    [Theory]
    [InlineData("$.a[?@.b == 'kilo']", "$['a'][9]")]
    [InlineData("$.a[?(@.b == 'kilo')]", "$['a'][9]")]
    [InlineData("$.a[?@>3.5]", "$['a'][1] $['a'][4] $['a'][5]")]
    [InlineData("$.a[?@.b]", "$['a'][6] $['a'][7] $['a'][8] $['a'][9]")]
    [InlineData("$[?@.*]", "$['a'] $['o']")]
    [InlineData("$[?@[?@.b]]", "$['a']")]
    [InlineData("$.o[?@<3, ?@<3]", "$['o']['p'] $['o']['q'] $['o']['p'] $['o']['q']")]
    [InlineData("$.a[?@<2 || @.b == \"k\"]", "$['a'][2] $['a'][7]")]
    [InlineData("$.a[?match(@.b, \"[jk]\")]", "$['a'][6] $['a'][7]")]
    [InlineData("$.a[?search(@.b, \"[jk]\")]", "$['a'][6] $['a'][7] $['a'][9]")]
    [InlineData("$.o[?@>1 && @<4]", "$['o']['q'] $['o']['r']")]
    [InlineData("$.o[?@.u || @.x]", "$['o']['t']")]
    [InlineData("$.a[?@.b == $.x]", "$['a'][0] $['a'][1] $['a'][2] $['a'][3] $['a'][4] $['a'][5]")]
    [InlineData("$.a[?@ == @]", "$['a'][0] $['a'][1] $['a'][2] $['a'][3] $['a'][4] $['a'][5] $['a'][6] $['a'][7] $['a'][8] $['a'][9]")]
    // "Not" binds tighter than "and", and "and" tighter than "or".
    [InlineData("$.a[?!@.b && @<3 || @==6]", "$['a'][2] $['a'][3] $['a'][5]")]
    [InlineData("$.a[?length(@.b) > 1]", "$['a'][9]")]
    [InlineData("$[?count(@.*) == 5]", "$['o']")]
    [InlineData("$[?value(@..u) == 6]", "$['o']")]
    public void FiltersValues(string query, string expected) => Assert.Equal(expected, Paths(Filters, query));

    [Theory]
    [InlineData("$.absent1 == $.absent2", true)]
    [InlineData("$.absent1 <= $.absent2", true)]
    [InlineData("$.absent == 'g'", false)]
    [InlineData("$.absent1 != $.absent2", false)]
    [InlineData("$.absent != 'g'", true)]
    [InlineData("1 <= 2", true)]
    [InlineData("1 > 2", false)]
    [InlineData("13 == '13'", false)]
    [InlineData("'a' <= 'b'", true)]
    [InlineData("'a' > 'b'", false)]
    [InlineData("$.obj == $.arr", false)]
    [InlineData("$.obj != $.arr", true)]
    [InlineData("$.obj == $.obj", true)]
    [InlineData("$.obj <= $.arr", false)]
    [InlineData("$.obj < $.arr", false)]
    [InlineData("$.obj <= $.obj", true)]
    [InlineData("1 <= $.arr", false)]
    [InlineData("true <= true", true)]
    [InlineData("true > true", false)]
    [InlineData("1.0e0 == 1", true)]
    [InlineData("9007199254740993 > 9007199254740992", true)]
    // Strings order by code point, not by UTF-16 unit.
    [InlineData("'\\uD83D\\uDE00' > '\\uFF5E'", true)]
    [InlineData("length('\\uD83D\\uDE00') == 1", true)]
    [InlineData("length($.obj) == 1", true)]
    [InlineData("length($.obj.x) == length($.absent)", false)]
    [InlineData("match('a\\u2028b', 'a.b')", true)]
    [InlineData("match('ab\\n', 'ab')", false)]
    [InlineData("match('a', '(')", false)]
    [InlineData("search('xaby', 'a|b')", true)]
    [InlineData("match('ab', 'a|b')", false)]
    // I-Regexp (RFC 9485) has no anchors, and its classes hold whole characters.
    [InlineData("match('^a$', '^a$')", true)]
    [InlineData("search('a', '^a$')", false)]
    [InlineData("match('\\uD83D\\uDE00', '[x\\uD83D\\uDE00]')", true)]
    [InlineData("search('\\uD83D\\uDE01', '[x\\uD83D\\uDE00]')", false)]
    [InlineData("match('\\uD83D\\uDE00b', '[a-\\uD83E\\uDD00]+')", true)]
    [InlineData("match('\\uD83E\\uDD01', '[\\uD83C\\uDF00-\\uD83E\\uDD00]')", false)]
    [InlineData("match('\\uD83D\\uDE00', '[^-a]')", true)]
    [InlineData("match('-', '[^-a]')", false)]
    [InlineData("search('\\uD83D\\uDE00', '[^\\uD83D\\uDE00]')", false)]
    [InlineData("match('\\uD83D\\uDE00', '[^\\\\P{L}]')", false)]
    // An uppercase Deseret letter and a rare Chinese character, both written as surrogate pairs.
    [InlineData("match('\\uD801\\uDC00', '\\\\p{Lu}')", true)]
    [InlineData("match('\\uD801\\uDC00', '\\\\P{Lu}')", false)]
    [InlineData("match('\\uD801\\uDC00', '[\\\\P{Lu}]')", false)]
    [InlineData("match('\\uD801\\uDC00', '[^\\\\P{Lu}]')", true)]
    [InlineData("match('a\\uD842\\uDFB7b', '[\\\\p{L}0]+')", true)]
    [InlineData("match('\\uD842\\uDFB7', '[^\\\\p{L}]')", false)]
    [InlineData("match('\\uD842\\uDFB7', '[\\\\P{Lu}]')", true)]
    [InlineData("match('\\uD83D\\uDE00', '[a-\\uFFFF]')", false)]
    [InlineData("match('b', '[a-\\uFFFF]')", true)]
    [InlineData("match('^', '[\\uD83D\\uDE00^a]')", true)]
    [InlineData("match('b', '[\\uD83D\\uDE00^a]')", false)]
    [InlineData("match('\\uD83D\\uDE00', '[\\uD83D\\uDE01-\\uD83D\\uDE00]')", false)]
    public void ComparesAsTheStandardSays(string comparison, bool expected) =>
        Assert.Equal(expected, JsonPath.Parse("$[?" + comparison + "]").Select(JsonData.Parse(Comparisons)).Count == 2);

    [Theory]
    [InlineData("")]
    [InlineData(" $")]
    [InlineData("$ ")]
    [InlineData("a")]
    [InlineData("$.")]
    [InlineData("$. a")]
    [InlineData("$..")]
    [InlineData("$.1a")]
    [InlineData("$[]")]
    [InlineData("$[a]")]
    [InlineData("$['a'")]
    [InlineData("$['a\"]")]
    [InlineData("$[\"\\'\"]")]
    [InlineData("$['\\uD800']")]
    [InlineData("$['\\x']")]
    [InlineData("$[01]")]
    [InlineData("$[-0]")]
    [InlineData("$[1.0]")]
    [InlineData("$[9007199254740992]")]
    [InlineData("$[1:2:3:4]")]
    [InlineData("$[0,]")]
    [InlineData("$[?]")]
    [InlineData("$[?1]")]
    [InlineData("$[?'a' && @.b]")]
    [InlineData("$[?@.* == 1]")]
    [InlineData("$[?@..a == 1]")]
    [InlineData("$[?@ = 1]")]
    [InlineData("$[?@ == 01]")]
    [InlineData("$[?@ == [1]]")]
    [InlineData("$[?!@.a == 1]")]
    [InlineData("$[?(@.a == 1)")]
    [InlineData("$[?length(@.a)]")]
    [InlineData("$[?length(@.*) == 1]")]
    [InlineData("$[?length(@.a, @.b) == 1]")]
    [InlineData("$[?count(1) == 1]")]
    [InlineData("$[?match(@.a, 'a') == true]")]
    [InlineData("$[?unknown(@.a)]")]
    [InlineData("$[?length (@.a) == 1]")]
    [InlineData("$[?True == @]")]
    public void RefusesQueriesOutsideTheGrammar(string query) => Assert.Throws<FormatException>(() => JsonPath.Parse(query));

    [Fact]
    public void MatchesReportNormalizedPathsAndPointers() {
        JsonPathMatch match = Assert.Single(JsonPath.Parse("$..z").Select(JsonData.Parse("""{"it's \\ a/b~\u000b\n":[{"z":true}]}""")));
        Assert.Equal("$['it\\'s \\\\ a/b~\\u000b\\n'][0]['z']", match.Path);
        Assert.Equal("/it's \\ a~1b~0\u000b\n/0/z", match.Pointer);
        Assert.True(match.Value.GetBoolean());
        // A normalized path is itself a query, for the same value.
        JsonData data = JsonData.Parse(Store);
        foreach (JsonPathMatch each in JsonPath.Parse("$..*").Select(data)) {
            Assert.Same(each.Value, Assert.Single(JsonPath.Parse(each.Path).Select(data)).Value);
            Assert.Same(each.Value, JsonPointer.Find(data, each.Pointer));
        }
    }

    [Fact]
    public void QueriesThatWouldRunWithoutEndStop() {
        JsonData wide = JsonData.Parse("[" + string.Join(",", Enumerable.Repeat("[0,1,2,3,4,5,6,7,8,9]", 1000)) + "]");
        Assert.Throws<InvalidOperationException>(() => JsonPath.Parse("$..[?count($..[?count($..*) > 0]) > 0]").Select(wide));
        // Every segment can double the selection.
        Assert.Throws<InvalidOperationException>(() => JsonPath.Parse("$" + string.Concat(Enumerable.Repeat("[0,0]", 40))).Select(JsonData.Parse(new string('[', 41) + new string(']', 41))));
        Assert.Throws<FormatException>(() => JsonPath.Parse("$[?" + new string('(', 100_000)));
        Assert.Throws<FormatException>(() => JsonPath.Parse(string.Concat(Enumerable.Repeat("$[?@", 100_000))));
        Assert.Throws<FormatException>(() => JsonPath.Parse("$[?" + string.Concat(Enumerable.Repeat("length(", 100_000))));
        // The values a filter compares count as well, not only the comparisons.
        JsonData numbers = JsonData.CreateArray(Enumerable.Range(0, 20_000).Select(i => JsonData.CreateNumber(i)));
        JsonData same = JsonData.CreateObject(new[] {
            new KeyValuePair<string, JsonData>("items", numbers), new KeyValuePair<string, JsonData>("left", numbers), new KeyValuePair<string, JsonData>("right", JsonData.Parse(numbers.ToString())),
            new KeyValuePair<string, JsonData>("text", JsonData.CreateString(new string('a', 1_000_000))), new KeyValuePair<string, JsonData>("other", JsonData.CreateString(new string('a', 1_000_000)))
        });
        foreach (string filter in new[] { "$.left == $.right", "$.text < $.other", "length($.text) == 1" }) {
            Assert.Throws<InvalidOperationException>(() => JsonPath.Parse("$.items[?" + filter + "]").Select(same));
        }
        // Two arrays that repeat one value, and two objects with the same long name.
        JsonData Repeated(int count) => JsonData.CreateArray(Enumerable.Repeat(JsonData.CreateNull(), count));
        JsonData Named() => JsonData.Parse("{\"" + new string('n', 1_000_000) + "\":0}");
        foreach ((JsonData left, JsonData right) in new[] { (Repeated(20_000), Repeated(20_000)), (Named(), Named()) }) {
            JsonData document = JsonData.CreateObject(new Dictionary<string, JsonData> { ["left"] = left, ["right"] = right, ["items"] = Repeated(20_000) });
            Assert.Throws<InvalidOperationException>(() => JsonPath.Parse("$.items[?$.left == $.right]").Select(document));
        }
        using var cancelled = new CancellationTokenSource();
        cancelled.Cancel();
        Assert.Throws<OperationCanceledException>(() => JsonPath.Parse("$").Select(wide, cancelled.Token));
    }
}
