using System.Text;

namespace OfficeIMO.OfficeLook;

/// <summary>One page, sheet or slide: its code, what it shows and how it should look.</summary>
internal sealed record LookPage(string File, string Code, string Title, string Expected);

/// <summary>Collects the pages while the files are written, so the list in the README always matches the files.</summary>
internal sealed class LookBook {
    private readonly List<LookPage> _pages = new();
    private readonly List<string> _failures = new();

    internal LookBook(string outputDirectory) => OutputDirectory = outputDirectory;

    internal string OutputDirectory { get; }
    internal IReadOnlyList<LookPage> Pages => _pages;
    internal IReadOnlyList<string> Failures => _failures;

    internal string PathFor(string file) {
        string path = Path.Combine(OutputDirectory, file);
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        return path;
    }

    internal LookPage Add(string file, string code, string title, string expected) {
        if (_pages.Any(page => page.Code == code)) throw new InvalidOperationException($"The page code {code} is used twice.");
        var page = new LookPage(file, code, title, expected);
        _pages.Add(page);
        return page;
    }

    /// <summary>Runs one page. A feature that refuses the sample is reported, and the other pages are still written.</summary>
    internal void Try(LookPage page, Action body) {
        try {
            body();
        } catch (Exception exception) {
            _failures.Add($"{page.Code} {page.Title}: {exception.GetType().Name}: {exception.Message}");
        }
    }

    internal void Problem(string text) => _failures.Add(text);

    internal string ToMarkdown() {
        var text = new StringBuilder();
        foreach (IGrouping<string, LookPage> file in _pages.GroupBy(page => page.File)) {
            text.Append("\n### ").Append(file.Key).Append("\n\n| Page | Feature | Expected look |\n| --- | --- | --- |\n");
            foreach (LookPage page in file) {
                text.Append("| ").Append(page.Code).Append(" | ").Append(page.Title).Append(" | ")
                    .Append(page.Expected.Replace("|", "\\|")).Append(" |\n");
            }
        }
        return text.ToString();
    }
}
