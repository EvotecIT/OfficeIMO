using OfficeIMO.Json;
using Xunit;

namespace OfficeIMO.Json.Tests;

/// <summary>Checks pointers and patches against the examples of RFC 6901, RFC 6902 and RFC 7396.</summary>
public sealed class JsonPatchTests {
    [Theory]
    [InlineData("/foo/0", "\"bar\"")]
    [InlineData("/", "0")]
    [InlineData("/a~1b", "1")]
    [InlineData("/c%d", "2")]
    [InlineData("/i\\j", "5")]
    [InlineData("/k\"l", "6")]
    [InlineData("/ ", "7")]
    [InlineData("/m~0n", "8")]
    [InlineData("/foo/-", null)]
    [InlineData("/foo/01", null)]
    [InlineData("/foo/2", null)]
    [InlineData("/foo/0/x", null)]
    [InlineData("/missing", null)]
    public void PointersFindValues(string pointer, string? expected) {
        JsonData data = JsonData.Parse("""{"foo":["bar","baz"],"":0,"a/b":1,"c%d":2,"e^f":3,"g|h":4,"i\\j":5,"k\"l":6," ":7,"m~n":8}""");
        Assert.Equal(expected, JsonPointer.Find(data, pointer)?.ToString());
        Assert.Same(data, JsonPointer.Find(data, ""));
        Assert.Equal("/a~1b/m~0n//0", JsonPointer.Create("a/b", "m~n", "", "0"));
    }

    [Theory]
    [InlineData("foo")]
    [InlineData("/~")]
    [InlineData("/~2")]
    public void TextThatIsNotAPointerIsRefused(string pointer) {
        Assert.Throws<FormatException>(() => JsonPointer.Find(JsonData.Parse("{}"), pointer));
        Assert.Throws<JsonPatchException>(() => JsonPatch.Parse("[{\"op\":\"remove\",\"path\":\"" + pointer + "\"}]"));
    }

    [Theory]
    [InlineData("""{"foo":"bar"}""", """[{"op":"add","path":"/baz","value":"qux"}]""", """{"foo":"bar","baz":"qux"}""")]
    [InlineData("""{"foo":["bar","baz"]}""", """[{"op":"add","path":"/foo/1","value":"qux"}]""", """{"foo":["bar","qux","baz"]}""")]
    [InlineData("""{"baz":"qux","foo":"bar"}""", """[{"op":"remove","path":"/baz"}]""", """{"foo":"bar"}""")]
    [InlineData("""{"foo":["bar","qux","baz"]}""", """[{"op":"remove","path":"/foo/1"}]""", """{"foo":["bar","baz"]}""")]
    [InlineData("""{"baz":"qux","foo":"bar"}""", """[{"op":"replace","path":"/baz","value":"boo"}]""", """{"baz":"boo","foo":"bar"}""")]
    [InlineData("""{"foo":{"bar":"baz","waldo":"fred"},"qux":{"corge":"grault"}}""", """[{"op":"move","from":"/foo/waldo","path":"/qux/thud"}]""", """{"foo":{"bar":"baz"},"qux":{"corge":"grault","thud":"fred"}}""")]
    [InlineData("""{"foo":["all","grass","cows","eat"]}""", """[{"op":"move","from":"/foo/1","path":"/foo/3"}]""", """{"foo":["all","cows","eat","grass"]}""")]
    [InlineData("""{"baz":"qux","foo":["a",2,"c"]}""", """[{"op":"test","path":"/baz","value":"qux"},{"op":"test","path":"/foo/1","value":2.0}]""", """{"baz":"qux","foo":["a",2,"c"]}""")]
    [InlineData("""{"foo":"bar"}""", """[{"op":"add","path":"/child","value":{"grandchild":{}}}]""", """{"foo":"bar","child":{"grandchild":{}}}""")]
    [InlineData("""{"foo":"bar"}""", """[{"op":"add","path":"/baz","value":"qux","xyz":123}]""", """{"foo":"bar","baz":"qux"}""")]
    [InlineData("""{"foo":["bar"]}""", """[{"op":"add","path":"/foo/-","value":["abc","def"]}]""", """{"foo":["bar",["abc","def"]]}""")]
    [InlineData("""{"/":9,"~1":10}""", """[{"op":"test","path":"/~01","value":10}]""", """{"/":9,"~1":10}""")]
    [InlineData("""{"a":{"b":1}}""", """[{"op":"copy","from":"/a","path":"/c"},{"op":"replace","path":"/c/b","value":2}]""", """{"a":{"b":1},"c":{"b":2}}""")]
    [InlineData("""{"a":1}""", """[{"op":"add","path":"","value":[1]},{"op":"add","path":"/0","value":0}]""", "[0,1]")]
    [InlineData("""{"a":1,"b":2}""", """[{"op":"remove","path":"/a"},{"op":"add","path":"/a","value":3}]""", """{"b":2,"a":3}""")]
    [InlineData("""{"a":1,"b":2,"c":3,"d":4,"e":5,"f":6,"g":7,"h":8}""", """[{"op":"remove","path":"/b"},{"op":"add","path":"/i","value":9},{"op":"add","path":"/b","value":2},{"op":"move","from":"/a","path":"/j"},{"op":"replace","path":"/i","value":0}]""", """{"c":3,"d":4,"e":5,"f":6,"g":7,"h":8,"i":0,"b":2,"j":1}""")]
    [InlineData("[1]", "[]", "[1]")]
    public void PatchesChangeACopy(string json, string patch, string expected) {
        JsonData target = JsonData.Parse(json);
        Assert.Equal(expected, JsonPatch.Parse(patch).Apply(target).ToString());
        Assert.Equal(json, target.ToString());
    }

    [Theory]
    [InlineData("""[{"op":"test","path":"/baz","value":"bar"}]""", 0)]
    [InlineData("""[{"op":"add","path":"/baz/bat","value":"qux"}]""", 0)]
    [InlineData("""[{"op":"test","path":"/s","value":10}]""", 0)]
    [InlineData("""[{"op":"remove","path":"/s"},{"op":"remove","path":"/s"}]""", 1)]
    [InlineData("""[{"op":"replace","path":"/none","value":1}]""", 0)]
    [InlineData("""[{"op":"replace","path":"/list/-","value":1}]""", 0)]
    [InlineData("""[{"op":"add","path":"/list/2","value":1}]""", 0)]
    [InlineData("""[{"op":"add","path":"/list/x","value":1}]""", 0)]
    [InlineData("""[{"op":"move","from":"/o","path":"/o/p"}]""", 0)]
    [InlineData("""[{"op":"move","from":"/none","path":"/none"}]""", 0)]
    [InlineData("""[{"op":"copy","from":"/none","path":"/x"}]""", 0)]
    [InlineData("""[{"op":"remove","path":""}]""", 0)]
    public void PatchesThatDoNotFitNameTheOperation(string patch, int operation) {
        JsonData target = JsonData.Parse("""{"baz":"qux","s":"10","list":[0],"o":{"p":1}}""");
        Assert.Equal(operation, Assert.Throws<JsonPatchException>(() => JsonPatch.Parse(patch).Apply(target)).OperationIndex);
    }

    [Theory]
    [InlineData("{}")]
    [InlineData("[1]")]
    [InlineData("""[{"op":"add","path":"/a"}]""")]
    [InlineData("""[{"op":"copy","path":"/a"}]""")]
    [InlineData("""[{"op":"spam","path":"/a"}]""")]
    [InlineData("""[{"op":"remove"}]""")]
    [InlineData("""[{"op":"remove","path":null}]""")]
    [InlineData("""[{"op":"remove","path":"/a~2"}]""")]
    public void MalformedPatchesAreRefusedWhenRead(string patch) => Assert.Throws<JsonPatchException>(() => JsonPatch.Parse(patch));

    [Theory]
    [InlineData("""[{"op":"remove","op":"test","path":"/a"}]""")]
    [InlineData("""[{"op":"remove","path":"/a","1":1,"2":2,"3":3,"4":4,"5":5,"6":6,"7":7,"8":8,"9":9,"path":"/b"}]""")]
    public void PatchesWithARepeatedMemberAreRefused(string patch) => Assert.Throws<FormatException>(() => JsonPatch.Parse(patch));

    [Theory]
    [InlineData("""{"a":1,"b":{"c":[1,2,3]},"d":null}""", """{"b":{"c":[1,9,2,3],"x/y":null},"e":[]}""")]
    [InlineData("[1,2,3,4,5]", "[1,5]")]
    [InlineData("""[{"n":1},{"n":2}]""", """[{"n":1},{"n":3},{"n":4}]""")]
    [InlineData("[]", "{}")]
    [InlineData("1", "1.0")]
    public void ComparedDocumentsGiveAPatchBetweenThem(string source, string target) {
        JsonData before = JsonData.Parse(source), after = JsonData.Parse(target);
        JsonPatch patch = JsonPatch.Parse(JsonPatch.Create(before, after).ToString());
        Assert.True(JsonData.DeepEquals(after, patch.Apply(before)));
    }

    [Theory]
    [InlineData("""{"a":"b"}""", """{"a":"c"}""", """{"a":"c"}""")]
    [InlineData("""{"a":"b"}""", """{"b":"c"}""", """{"a":"b","b":"c"}""")]
    [InlineData("""{"a":"b"}""", """{"a":null}""", "{}")]
    [InlineData("""{"a":"b","b":"c"}""", """{"a":null}""", """{"b":"c"}""")]
    [InlineData("""{"a":["b"]}""", """{"a":"c"}""", """{"a":"c"}""")]
    [InlineData("""{"a":"c"}""", """{"a":["b"]}""", """{"a":["b"]}""")]
    [InlineData("""{"a":{"b":"c"}}""", """{"a":{"b":"d","c":null}}""", """{"a":{"b":"d"}}""")]
    [InlineData("""{"a":[{"b":"c"}]}""", """{"a":[1]}""", """{"a":[1]}""")]
    [InlineData("""["a","b"]""", """["c","d"]""", """["c","d"]""")]
    [InlineData("""{"a":"b"}""", """["c"]""", """["c"]""")]
    [InlineData("""{"a":"foo"}""", "null", "null")]
    [InlineData("""{"a":"foo"}""", "\"bar\"", "\"bar\"")]
    [InlineData("""{"e":null}""", """{"a":1}""", """{"e":null,"a":1}""")]
    [InlineData("[1,2]", """{"a":"b","c":null}""", """{"a":"b"}""")]
    [InlineData("{}", """{"a":{"bb":{"ccc":null}}}""", """{"a":{"bb":{}}}""")]
    public void MergePatchesFollowTheStandard(string target, string patch, string expected) =>
        Assert.Equal(expected, JsonMergePatch.Apply(JsonData.Parse(target), JsonData.Parse(patch)).ToString());

    [Fact]
    public void MergePatchesAreBuiltFromTwoDocuments() {
        JsonData before = JsonData.Parse("""{"a":1,"b":{"c":2,"d":3},"e":[1],"f":5}"""), after = JsonData.Parse("""{"b":{"c":2,"d":4},"e":{"x":1},"f":5}""");
        JsonData patch = JsonMergePatch.Create(before, after);
        Assert.Equal("""{"a":null,"b":{"d":4},"e":{"x":1}}""", patch.ToString());
        Assert.True(JsonData.DeepEquals(after, JsonMergePatch.Apply(before, patch)));
        Assert.Throws<ArgumentException>(() => JsonMergePatch.Create(before, JsonData.Parse("""{"a":null}""")));
    }

    [Fact]
    public void DocumentsAtTheNestingLimitCanBeCompared() {
        JsonData before = JsonData.Parse("[0,1]"), after = JsonData.CreateNull();
        for (int i = 0; i < 1023; i++) after = i == 1021 ? JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>("a/b", after) }) : JsonData.CreateArray(new[] { after });
        after = JsonData.CreateArray(new[] { JsonData.CreateNumber(0), after });
        JsonPatch patch = JsonPatch.Create(before, after);
        Assert.True(JsonData.DeepEquals(after, patch.Apply(before)));
    }

    // Written out, each of these documents would have two to the 40th power leaves.
    [Fact]
    public void SharedSubtreesAreMergedAndComparedOnce() {
        static JsonData Shared(string leaf) {
            JsonData value = JsonData.Parse(leaf);
            for (int i = 0; i < 40; i++) value = JsonData.CreateObject(new[] { new KeyValuePair<string, JsonData>("a", value), new KeyValuePair<string, JsonData>("b", value) });
            return value;
        }
        JsonData before = Shared("""{"x":1}"""), after = Shared("""{"y":2}""");
        Assert.True(JsonData.DeepEquals(after, JsonMergePatch.Apply(JsonData.Parse("{}"), after)));
        Assert.True(JsonData.DeepEquals(after, JsonMergePatch.Apply(before, JsonMergePatch.Create(before, after))));
        Assert.True(JsonData.DeepEquals(after, JsonPatch.Create(before, after).Apply(before)));
    }

    [Fact]
    public void ATargetThatNeedsTooManyOperationsIsRefused() {
        JsonData target = JsonData.CreateNull();
        for (int i = 0; i < 1022; i++) target = JsonData.CreateArray(new[] { target });
        for (int i = 0; i < 2; i++) target = JsonData.CreateArray(Enumerable.Repeat(target, 100_000));
        Assert.Throws<InvalidOperationException>(() => JsonPatch.Create(JsonData.CreateNull(), target));
    }

    [Fact]
    public void PatchesCannotGrowADocumentWithoutLimit() {
        // Each copy of the whole document into itself doubles its size and adds a level.
        string doubling = "[" + string.Join(",", Enumerable.Repeat("""{"op":"copy","from":"","path":"/-"}""", 60)) + "]";
        Assert.Throws<JsonPatchException>(() => JsonPatch.Parse(doubling).Apply(JsonData.Parse("[1]")));
        // Moving a value into another one adds a level each time.
        string nested = "[" + string.Join(",", Enumerable.Repeat("""{"op":"add","path":"/x","value":{}},{"op":"move","from":"/a","path":"/x/a"},{"op":"move","from":"/x","path":"/a"}""", 5_000)) + "]";
        Assert.Throws<JsonPatchException>(() => JsonPatch.Parse(nested).Apply(JsonData.Parse("""{"a":{}}""")));
        string deepPointer = string.Concat(Enumerable.Repeat("/a", 100_000));
        Assert.Throws<JsonPatchException>(() => JsonPatch.Parse("[{\"op\":\"remove\",\"path\":\"" + deepPointer + "\"}]"));
    }
}
