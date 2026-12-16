using OfficeIMO;
using OfficeIMO.Markdown;

using var introduction = MarkdownDocument.Create();
introduction.AddHeading("OfficeIMO NativeAOT");
introduction.AddParagraph("Markdown rendering is executing inside the published native binary.");
string markdown = introduction.ToMarkdown();

if (!markdown.Contains("# OfficeIMO NativeAOT", StringComparison.Ordinal)) {
    throw new InvalidOperationException("The Markdown renderer lost its heading.");
}

Console.WriteLine("PASS | Markdown composition and rendering");

using var document = MarkdownDocument.Create();
var options = new MarkdownTableOptions();
options.Order.Add(nameof(Stock.Count));
options.HeaderRenames[nameof(Stock.Count)] = "In stock";
var table = document.AddTable(new[] { new Stock { Product = "Paper", Count = 12 } }, options);
if (table.Headers[0] != "In stock" || table.Rows[0][0] != "12" || table.Rows[0][1] != "Paper") {
    throw new InvalidOperationException("Typed Markdown table projection lost its declared properties or fields.");
}

var dictionaries = document.AddTable(new[] { new StockDictionary() });
if (dictionaries.Headers[0] != "Count" || dictionaries.Rows[0][0] != "24") {
    throw new InvalidOperationException("Generic dictionary projection lost its keys or values.");
}

bool rejectedEmptyDictionary = false;
try {
    document.AddTable(Array.Empty<IReadOnlyDictionary<string, object?>>());
} catch (ArgumentException) {
    rejectedEmptyDictionary = true;
}
if (!rejectedEmptyDictionary) {
    throw new InvalidOperationException("An empty dictionary sequence must not expose dictionary metadata as table columns.");
}

Console.WriteLine("PASS | Typed Markdown tables, shared options and generic dictionary rows");

using var post = MarkdownDocument.Create();
post.FrontMatter(new PostHeader { Title = "NativeAOT", Enabled = "yes", Tags = new[] { "aot", "yaml" } });
post.AddHeading("Post");
var frontMatterSource = post.ToMarkdown(new MarkdownSaveOptions { NewLine = "\n" });
FrontMatterBlock header = MarkdownDocument.Parse(frontMatterSource).DocumentHeader
    ?? throw new InvalidOperationException("The front matter was not read back.");
if (header.Select("Tags[1]")?.AsString() != "yaml" || header.FindEntry("Enabled")?.Value.AsString() != "yes"
    || header.Yaml is null || !frontMatterSource.StartsWith(header.Render() + "\n", StringComparison.Ordinal)) {
    throw new InvalidOperationException("Front matter lost a value or changed on the YAML round trip.");
}

Console.WriteLine("PASS | YAML front matter written, read and round-tripped");

internal sealed class Stock {
    public string Product { get; set; } = "";
    public int Count;
}

// This fixture deliberately has no non-generic IDictionary implementation.
internal sealed class StockDictionary : IReadOnlyDictionary<string, int> {
    private readonly Dictionary<string, int> _values = new() { ["Count"] = 24 };
    public int this[string key] => _values[key];
    public IEnumerable<string> Keys => _values.Keys;
    public IEnumerable<int> Values => _values.Values;
    public int Count => _values.Count;
    public bool ContainsKey(string key) => _values.ContainsKey(key);
    public bool TryGetValue(string key, out int value) => _values.TryGetValue(key, out value);
    public IEnumerator<KeyValuePair<string, int>> GetEnumerator() => _values.GetEnumerator();
    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
}

internal sealed class PostHeader {
    public string Title { get; set; } = "";
    public string Enabled { get; set; } = "";
    public string[] Tags { get; set; } = Array.Empty<string>();
}
